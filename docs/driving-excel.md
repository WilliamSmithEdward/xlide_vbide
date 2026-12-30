# Driving Excel

How to get a running Excel into a state something can drive, what the xlide api can do once it
is there, where the api stops, and what still has to go through COM or the harness.

Written 2026-08-07 and **kept current**: anything added to the door, the client, or the harness
belongs here the same day. A door nobody can find the handle for is a door nobody opens.

> ## 📖 The API reference is [**xlide-api.md**](xlide-api.md)
>
> **That document is the authority on the api itself**: every route with its arguments and what it
> answers, the reasoning behind each one, and the failures each was built after. Read it when you
> need to know what a route DOES.
>
> **This document is the operational guide**: how to get a host into a state that can be driven at
> all, which loop to use for which change, where the api stops, and what still needs COM or CDP.
> Read it when you need to know how to GET somewhere.
>
> The two are kept in step by the gate. `tools\harness\audit-routes.mjs` reads the routes out of
> the shim and fails when one is missing from either document, has no client method, or is driven
> by no probe at all.

Also: [working-with-modals.md](working-with-modals.md) is the rules for opening a modal at all,
and [testing.md](testing.md) is the gate.

**Handing the api to an agent** is one sentence: *read
`%LOCALAPPDATA%\xlide_vbide\xlide-api-*.json`, GET the `agent` URL inside it, and follow
`next`.* The discovery file names the HOST (excel/word/powerpoint) so the agent knows which
object model it is writing against, and the `agent` route teaches the rest - the route table
as data, runnable recipes, the host object model (`model`), the analyzer's rules
(`analyzer`). Code already running in the host has an even shorter path, no HTTP and no
setting: `GetObject(, "Xlide.Api").Request("state")` - measured at 0.10ms per call from VBA
against 0.89ms over HTTP. Both doors are in
[xlide-api.md](xlide-api.md#an-agents-first-request).

**Several hosts at once is a designed state.** Every session - an Excel, a Word, another
Excel - publishes its own discovery file and answers its own HTTP door concurrently. The
inside door's ONE name binds one registration (the first, then the survivor when it closes),
so whoever holds `Xlide.Api` FEDERATES: `Request("sessions")` lists the live fleet, and a
target opening `@` reaches any of it - `Request("@word/state")` answers for the Word session,
`Request("@12345/agent")` for a pid exactly - proxied to that session's own door with its own
key, which the caller never sees. A host name that matches two sessions refuses and says to
address by pid. Suites and probes pick their session the same way everything else does:
`open()` reads `XLIDE_PID` (or `XLIDE_PROJECT`) when the caller passed nothing, so
`XLIDE_PID=1234 node tools\harness\colouring.mjs` runs any suite against any session with
no per-suite plumbing; the PowerShell suites take `-ProcessId`.

---

## 1. Getting to a drivable state

Four things have to be true, and each of them has cost a session.

### The door has to be open

Every build carries the api; a RELEASE build keeps it shut until someone turns it on from the
agent card (the robot button), and remembers the choice in `api.enabled`. A DEV build opens it
unless `api.enabled` says otherwise - which is a setting a previous session can have left behind,
so it is worth reading before concluding the machine is broken. If `discover()` finds nothing,
check this first, then check the build.

A Release shim also has no DevTools port whatever the api is doing: that flag is `#if DEBUG` and
the gate fails if it appears in a published binary.

```bash
dotnet publish src\Xlide.Vbe.Shim\Xlide.Vbe.Shim.csproj -c Debug -r win-x64
```

The whole of it, as something to paste. Nothing here is on the system PATH, and forgetting any
of it fails confusingly rather than clearly:

Nothing below is on the system PATH; forgetting any of it fails confusingly rather than clearly.

```powershell
# The SDK (user-local .NET 10.0.302).
$env:PATH = "$env:LOCALAPPDATA\Microsoft\dotnet;$env:PATH"

# NativeAOT publishing finds the linker through vswhere. Without this the error text reads as a
# linker fault, not a discovery fault.
$env:PATH = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer;$env:PATH"

# Required to RUN anything framework-dependent, or it reports .NET is not installed.
$env:DOTNET_ROOT = "$env:LOCALAPPDATA\Microsoft\dotnet"
```

VS Build Tools 2026 (C++ workload), Node 24, Excel 365 x64 16.0.20228, VBA 7.1, Windows 11.

### Excel must be started as an ordinary process

```bash
tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\RenameFixture.xlsm -Fresh
```

For a repeatable password-locked VBA project test, use the checked-in
[`LockedProjectFixture.xlsm`](../tools/harness/fixtures/LockedProjectFixture.xlsm) and its
[`README`](../tools/harness/fixtures/README.md). It covers the locked Explorer row, the native
VBE password prompt, and the modules shown after unlock.

**Always with `-Fresh`.** Excel reuses one process for several workbooks, so launching while an
older instance is still shutting down attaches to that one and the script dies on "Could not reach
Excel NNNN through its window". It is not a real failure and it costs a minute every time. The
switch closes the Excel this harness started first - the one holding a fixture or chaos workbook,
by its id - and waits for it to go. Every other Excel stays, whoever started it: yours, and
another automation's hidden instances, which a stop by name was ending mid-statement (#24). When
one stays, the fixture starts in a process of its own, and the launcher says which it left.

**Which host is ours is read from the command line first, and only then over COM.** A host
launched on a file under `artifacts\fixtures`, `artifacts\chaos` or `tools\harness\fixtures` is
this harness's whether or not its object model will answer, and there are seconds in every
launch when it will not - three files opening at once, a modal up, a teardown half done. That
window used to be read as "a stranger's", the instance was left standing, and the next group
opened one of the same files beside it, at which point the host asked the developer whether to
open it read-only. A `Win32_Process` command line settles it with no COM, no window and no
running object table; the COM census still runs for a host whose command line says nothing,
which is the one a developer opened a fixture in by hand.

All three launchers do this. Excel was fixed in September when a release gate put "File in Use"
on the owner's screen; `Start-Word.ps1` and `Start-Access.ps1` carried the same census until
2026-09-19, and both were reproduced before being changed: read at the moment of launch, Word's
document walk and Access's database read each answer nothing, so each left its own host standing
and opened a second on the same file - Word with "open a read only copy" in front of the
developer and a launcher that could then not reach the Word it had just started, Access with two
hosts on one `.accdb`, both with the add-in loaded.

The attach that follows waits for a window **with an `Application` on it**, not merely for a
window. An `EXCEL7` exists before the workbook behind it does, and the object model handed back
by that one answers no property at all - the launcher died on `DisplayAlerts` and took a whole
gate step with it. Both were one defect wearing two faces: an empty COM read believed as fact
(2026-09-13).

**Every launch used to cost a failed Windows sign-in (#29).** WebView2 runtimes 152 to 154, and
Edge itself, call LogonUser with an invalid password as the current user each time a browser
environment starts: a Security event 4625 each time, and Windows 11's default policy locks a local
account after ten in ten minutes. The owner's machine logged 176 of them and 11 lockouts in one
day, in bursts that match the harness opening Office over and over. The shim now creates its
environments with
`--disable-features=AutofillAiWalletPrivatePasses` in every build, and the gate fails a Release
binary that does not carry it. `page-probe.mjs` passes the same flag to the headless Edge it
starts, because one probe without it moved the count by one and the gate runs a dozen. Office's
own add-in host starts a WebView2 of its own in every Excel, which is not ours to change; it did
not move the count on the launch measured. Read the count as a NUMBER before and after anything
that starts browsers:

```powershell
[int]([ADSI]"WinNT://./$env:USERNAME,user").BadPasswordAttempts.Value
```

Without `.Value` it is a property collection, which prints like a number and does not compare
like one, so a loop meant to stop when the count rises never stops.

Not `New-Object -ComObject Excel.Application`. A host created through automation runs in
**embedding mode** and loads **no add-ins**, so the thing under test is never there. It has to be
`EXCEL.EXE <workbook>` with a document on the command line, so it initialises promptly.

### The editor must be opened

Excel loads VBE add-ins when the **VBE** starts, not when Excel does. Nothing is under test until
the editor is up - and it is opened through Excel's own ribbon command, not the object model:

```powershell
$excel.CommandBars.ExecuteMso('VisualBasic')      # not $excel.VBE.MainWindow.Visible
```

`$excel.VBE` is one of the two properties "Trust access to the VBA project object model" gates,
and with that off it is **null**, so the obvious line fails - or worse, is swallowed by a
try/catch and the script carries on believing the editor is open. `ExecuteMso` is not gated.
`tools\harness\Open-VbeEditor.ps1` is that one line with the reason attached, and every harness
script goes through it.

`Start-Excel.ps1` does this, along with the two things around it that are easy to get wrong:

- **Attaching through the window, not the running object table.** A host publishes itself in the
  ROT ten to forty seconds after it is visibly ready, and none of that wait says anything about
  the add-in. `AccessibleObjectFromWindow(EXCEL7 window, OBJID_NATIVEOM)` answers in under a
  second and names the instance by window, so there is no chance of adopting a different one.
- **Clearing Excel's resiliency keys.** A harness terminates Excel by design and Excel reads
  termination as a crash: on the next start it offers document recovery and disables what it
  blames, both of which stand in front of the thing being tested.

### Word and Access have their own launchers

`Start-Word.ps1` and `Start-Access.ps1` are the same three rules for the other two hosts, and
each carries the one thing its host does differently. Word's document pane is `_WwG` and sits a
few levels under the frame. Access has no document window worth walking to at all - its MDI
children are forms and reports - so its top-level `OMain` frame is asked instead, and what
OBJID_NATIVEOM answers there is **the Application itself** rather than a Window. That one call
lives in `AccessAttach.psm1` for the launcher and the fixture generator to share.

```powershell
tools\harness\Start-Access.ps1 -Database artifacts\fixtures\AccessFixture.accdb -Fresh
node tools\harness\access.mjs
```

Access keeps one database per process, so there is no joining several on a command line, and its
`-Fresh` closes the Access this harness started rather than an Excel - attributed from the
command line first and over COM only for a process whose command line names nothing of ours,
because an Access that is still opening answers neither. The database is built by
`tools\New-AccessFixture.ps1`, which has to save each module by name through `DoCmd`: Access,
alone among the hosts, does not write a module created through the object model into the file
when the file is saved, so a session closed without that leaves the modules behind.

```powershell
tools\harness\Start-Word.ps1 -Document artifacts\fixtures\WordFixture.docm -Fresh
node tools\harness\word.mjs
```

Word's document is built by `tools\New-WordFixture.ps1`, through the door like the others, and it
names the document on every write: Word's Normal template is a VBA project in every session, so
the editor holds two projects for one document and "the active project" is a real question there.
The launcher's `-Fresh` closes only the Words this harness started, and when somebody else's Word
is up the fixture opens in a process of its own (`/w`, or `-Separate`), so the door is in the
process whose pid the launcher printed. The fixture is also where Word turned out to rename its
project after every save - the project's `FileName` names Word's `~WRLnnnn.tmp` - which every
reader of a project's file now goes through one resolver for ([lessons.md](lessons.md) finding
81).

### The door must be found

Each session writes `%LOCALAPPDATA%\xlide_vbide\xlide-api-<pid>.json` with its port, token and
DevTools port. The client reads them:

```js
import { open, discover } from "./xlide-api.mjs";
const api = await open({ project: "RenameFixture.xlsm" });    // or { pid }, or nothing when there is one
```

A discovery file **outlives a killed Excel**, so `discover()` proves liveness by asking each one
for `state` before returning it.

PowerShell scripts find the door the same way, through `tools\harness\XlideApi.psm1` - never by
taking the first Excel `Get-Process` answers, which with two Excels open drives the wrong one:

```powershell
Import-Module tools\harness\XlideApi.psm1 -Force
$found = Get-XlideApi                  # the one live session; -ProcessId pins, -TimeoutSeconds waits
Invoke-RestMethod "$($found.Base)/state"
```

`Find-XlideApi` is `discover()` (every live session, newest first, never throws); `Get-XlideApi`
is `open()` (exactly one, or a refusal naming the candidates).

### Then ask whether it is healthy

```bash
node tools\harness\xlide-api.mjs doctor
```

`findings` empty is the only summary worth trusting. It answers the questions that cost the most
when nobody thinks to ask them: is this session running the code that was just built, is the
engine up, are the ghost readers attached, **is a dialog standing**.

---

## 2. The development loop

**The page and the shim have different loops, and using the shim's loop for a page change wastes
about a minute an iteration.**

| Changed | What is needed | Why |
| --- | --- | --- |
| `ui/editor/**` | `tools\page.ps1` | The bundle is served over loopback from a folder on disk, read per request. Copy and reload. **No restart.** |
| `src/Xlide.Vbe.Shim/**` | close Excel, `dotnet publish`, restart | A host holds an add-in library open for its lifetime. Nothing can replace a file Excel is holding. |
| `engine/**` | `npm run package`, then restart | The add-in runs `engine\dist\xlide-engine.exe`. `npm run build` writes only the bundle, which nothing at runtime reads. |

```bash
tools\page.ps1
```

typechecks, builds, copies into the published shim's `ui\editor\dist`, and reloads every live
editor - reporting the build stamp each is now running, which is what proves the running page is
the one just made. `-NoTypecheck` skips the check; `-NoDeploy` builds without touching the
publish tree.

There were two of these until 2026-08-11, and this guide pointed at the wrong one.
`Update-Page.ps1` computed the same publish path, did the same copy and called the same reload
script, without the typecheck or the build-stamp proof. Two scripts for one loop means the one
nobody runs is the one that rots.

> Excel holds **both** the shim DLL and the engine executable. `npm run package` fails with a
> copyfile error while Excel is running, and the gate's `engine executable is current` step then
> fails on the next run.

---

## 3. What the api can do

### Day to day, drive it directly. Do not write a script

**The suites are for regressions, not for questions** (the developer, 2026-08-07). A full pass over
com-leak, format-positions, three-copies and immediate-watch is about two and a half minutes plus
an Excel restart, and paying that to find out what the caret is doing is what makes a loop feel
slow. A new `.mjs` per question is worse: it leaves the repo full of files nobody runs twice.

The client is a CLI, with a verb per route. No file needed:

```bash
node tools\harness\xlide-api.mjs doctor
node tools\harness\xlide-api.mjs ui
node tools\harness\xlide-api.mjs problems
node tools\harness\xlide-api.mjs module Helpers
node tools\harness\xlide-api.mjs immediate "?1+1"
node tools\harness\xlide-api.mjs act format
```

For anything the CLI does not cover, a `node -e` against the module answers in one line.

**Write a suite when the check is a regression worth keeping**: something that was broken, is now
fixed, and must fail if it breaks again. Those earn a place in the gate. **Run the full suite**
before a commit touching the editor surface, COM or the engine, and whenever a crash or a leak is
suspected. A manual check you keep repeating is the signal it has earned a suite, which is how all
four of the current ones arrived.

The gate has three tiers, and a suite's cost decides its tier (2026-08-12):

```bash
tools\verify.ps1            # headless, ~40s: builds, tests, probes, seams. Every commit.
tools\verify.ps1 -Live      # + two Excel sessions, ~5 min. Commits touching editor, COM, engine.
tools\verify.ps1 -Deep      # + completion content, non-ASCII round trip, the randomized
                            #   two-workbook walk. Before a release.
```

The -Live second session opens RenameFixture AND TwinFixture together: two workbooks holding
same-named modules is the state the cross-workbook defect class lives in, and it costs no extra
launch. rename-boundary.mjs runs there - the one question a single workbook cannot ask, whether
a rename crosses modules and stops at the workbook, byte for byte, through rename and undo.

### Every route, and how to call it

The reasoning behind each route is in [xlide-api.md](xlide-api.md); this is the mapping from route
to client method. **`tools\harness\audit-routes.mjs` proves this table complete**: it reads the
route cases out of the shim and fails when one is missing here, missing from the reference, or has
no client method. It runs in the gate, because a route table is exactly the kind of thing that is
complete on the day it is written and quietly is not, six routes later.

It also asks the question the first three do not: **does anything DRIVE this route?** Documented
and reachable is not covered, and two routes were neither driven nor known to be undriven until
somebody counted (2026-08-09). A route left out has to be named in the script's
`NOT_DRIVEN_ON_PURPOSE` with a reason, and a name there that turns out to be driven fails just as
loudly, so the list cannot become a pile of things somebody meant to get round to. One entry
stands: `drainfinalizers`, which is a bisecting tool rather than an assertion.

| Route | Client | |
| --- | --- | --- |
| `act` | `act(name, args)` | drives the surface through the methods a click reaches |
| `assert` | `assert(that, {value, timeoutMs})` | states a claim and waits for it |
| `await` | `until(predicate, {waitMs})` | waits for a condition IN the page |
| `bench` | `bench(what, {n})` | times a scenario: min, median, p95, max, raw samples |
| `breakpoint` | `breakpoint(module, line, {project, state})` | set, clear or toggle |
| `capture` | `capture(window, caption, { selector, pad })` | a BMP of the window, through PrintWindow. `"form"` photographs a RUNNING form by caption; `selector` crops to one element of the PAGE, which is how a widget gets looked at rather than measured |
| `caret` | `caret(line, {module, column, project})` | navigates first when a module is named |
| `command` | `command(name)` | any editor command by name |
| `compile` | `compile({waitMs})` | compiles; errors as DATA, modal cleared. On an error the surface then follows the editor's own caret to it: the module opens with the offending token selected, as the native editor leaves it, and a notice repeats the box's words (#86) |
| `changes` | `changes({action, project, module, round, which, label, limit, by})` | the change log: what happened to this project's module code, by whom, in rounds. Bare it lists them newest first with `+added -removed` per module; `action=text` answers what a module held before or after a round; `action=diff` lines the two up; `action=snapshot&label=` ends the round that is running and names it; `action=accept` marks the rounds so far as reviewed. Held in memory for the session: it writes no file anywhere. READ-ONLY - to put text back, read it and `writeModule` it, which lands in the log like any other write |
| `scm` | `scm({action, project, module, ref, message, folder, name, email, url, remote, limit, by, modules, timeoutMs})` | source control, one brain with the Source Control pane. Bare it answers the status: `state`, the folder and the repository root, the branch, `rows` (the LIVE project against the branch head), `outside` (folder files that differ from the live text), the branches, the last commit and a `suggestedMessage` from the change-log rounds since the last commit. `settings&folder=` remembers the folder, `init` makes a repository there, `identity` names the committer, `remote` attaches origin from `url` or re-points it, `commit` saves, exports and commits the `modules` named (none means every changed row) with `git commit --only`, `import` writes Folder rows into the project, `log`/`diff`/`show` read history, `open` opens a past version in a read-only tab, `restore` writes one back as a change-log round, `blame` maps the committed lines onto the editor's, `checkout` refuses over a dirty workbook and imports once it is clean, `fetch`/`pull`/`push`/`abort` run git and answer its words, a first push setting the upstream itself. Acting verbs ride as POST and answer the status after acting; commit and import carry it under `status`. Needs git.exe on the machine, and answers `state: noGit` without it |
| `powerquery` | `powerQuery({action, project, name, newName, description, deleteConnection, rewriteReferences, includeAnalysis, open, modal, apply, target, sheet, cell, tableName, mode, step, maxRows, maxColumns, drillPath, waitMs, enabled, prefix, search, namespace, kind, limit, body, timeoutMs})` | Excel Power Query API: `list`, `get` (with M analysis and lineage), `preview` (Tier 1 instant sheet/Data Model read or Tier 2 live Mashup evaluation with `step=`, `drillPath=`, or draft M body), `create`/`update` (raw M text or JSON body, plus `rewriteReferences=1` on rename), `delete`, `open`/`close` (code tab or `modal=1`), `load` (`worksheet`/`dataModel`/`worksheetAndModel`/`connectionOnly`), `refresh`/`refreshAll`, `fastCombine`, `analyze`, `outline`, `lineage`, `references`, `format` (`apply=1`), and `catalog` (Excel's 853-symbol M standard library). Core COM actions also answer on `InsideDoor`; M engine and blocking `load`/`refresh`/`preview` actions are HTTP-only |
| `sync` | `syncPlan(direction, {folder, mode, project})`, `syncApply(direction, {folder, mode, ids, select})`, `syncSettings({folder, exportMode, importMode})` | import and export. `syncPlan` answers what would happen without doing any of it; `syncApply` does it and answers what it did. Modes: export `exportAll\|trueUp`, import `updateOnly\|trueUpStandardClass`. **A FORM CARRIES THREE FILES**: its code, the binary sidecar the VBE's own exporter writes beside it, and `Name.form` - the design as xlide's markup, a row of its own that diffs and applies like any other. On import a `.form` goes through the markup's name-keyed diff (the same apply Ctrl+S makes), so an edit made in a text file reaches the control; a `.form` whose form is not in the project is skipped saying to add the form first |
| `component` | `component(action, {kind, name, newName, project})` | add, rename, remove: what a fixture is made of, from inside. `kind` takes 1/`module`/`standard`, 2/`class`, 3/`form` - and `form` is refused in Access, whose VBA has no UserForms. A name the project already holds is refused IN WORDS - the editor answers a duplicate with a bare `Unexpected HRESULT` naming neither the problem nor the module, which reads as the product having broken rather than as a name to change. A project stopped in the debugger refuses all three, saying so and naming the way out |
| `defaults` | `controlDefaults(type)` | what a control of a KIND holds UNTOUCHED, by property: the inventory the markup projection compares against to print only what a developer changed. Measured from a bare instance of the coclass MSForms registers - `Forms.CommandButton.1` and the rest, the same ProgIDs the add route takes - so no workbook is opened, no form is created, nothing appears on screen, and no table of ours can rot against the MSForms this machine actually has. Two honest gaps it reports rather than papers over: a control that will not come up outside a container answers few properties or none (a MultiPage answers one), and a bare control's FONT is not the font it would wear on a form, which inherits the form's - so fonts are compared against the form, never against this |
| `vocabulary` | `markupVocabulary(module, project)` | the markup language's whole vocabulary: every kind a document can name, its ProgID, whether it holds children, and every property it offers - with the type it takes, what an untouched control holds, its enum's members, and the type library's own sentence about it. The table the designer tab's completions and hovers answer from, which is what makes it worth reading from a suite: compare what the page OFFERS (`act designerComplete`) against what the host MEASURED, rather than against a list written down twice. `module` names a live form so the FORM's own entry can be described; without it every other kind still answers |
| `designer` | `designer(module, project)` / `designerEdit(action, args)` / `designerMarkup(module, project)` / `applyMarkup(module, text, project)` | a UserForm's design as data - every control with its type, container and geometry - and the three mutations that build one: `add` (by toolbox name or ProgID, into the form or a named Frame/Page), `remove`, `set` (answers what the property reads back; `Font.Size` dotting reaches the font; the form's own Width/Height go through the component's Properties). `designerMarkup` answers the same form as TEXT in the markup layer's language, and `applyMarkup` applies an edited document back as a name-keyed diff. The M1 and M2 instruments of [userform-designer.md](userform-designer.md); `form-plan.mjs` + `designer-features.mjs` build and verify a whole form with them |
| `pane` | `pane(action, {module, project, answer, face})` | open or close a module's tab; an open that finds no such module throws rather than answering ok. `face: "design"` opens or closes a FORM's designer tab instead - the markup-beside-visual tab, product state rather than a mirror, since the native designer window stays down on purpose; a non-form is refused. `closeNative` closes the HOST's pane window through the editor's own pane list - the host-originated direction, no unwritten-edits question, because the native close box asks none |
| `palette` | `paletteHide()` | puts the Object Browser palette away the way its close box does: hidden, state intact. The summons is `command("objectBrowser")`, which never meant toggle |
| `frame` | `frame(action)` | the editor window itself: `close` posts the developer's own X click and the outcome is read off `state().frameVisible`; `show` is synchronous and its reply is the outcome |
| `session` | `session("cancelledShutdown")` | a shutdown begun and cancelled, so the watchdog revives the session (the 2026-08-02 dead-add-in field failure). The reply beats the teardown; after it this port is dead, so re-`discover()` for the revived session's new port and `startedAt`. `session-lifecycle.mjs` drives it in the `-Deep` gate |
| `projects` | `projects()` / `projectHolding(module)` | EVERY open workbook, which `project()` cannot answer: it answers about one. An unsaved workbook answers by the host's own name for it - "Book1" - the same axis as saved ones, and that name resolves as a `project` argument everywhere (#14) |
| `file` | `file("close", {project, saveChanges})` | closes one open file, the save question answered in the request: `saveChanges` required, 0 discards, 1 saves (and 1 on a never-saved workbook raises the host's own Save As). The ONE safe route for the gesture - an immediate line runs inside the active project, so a close typed there kills the editor (#13); the evaluator refuses those lines and points here |
| `settings` | `settings()` / `settings({...})` | read them, or change one without restating the rest. `designerSnap` is `grid`, `objects` or `off` - the designer's snapping, one or the other. `insertOptionExplicit` (default true) makes every module xlide creates start with `Option Explicit`; restore never seeds. `theme` is `system` (follows Windows' app mode), `light`, `dark`, a color theme's name (#265), or `high-contrast` (follows Windows too), `high-contrast-light` or `high-contrast-dark`; the page, the title bar and the Object Browser follow it (#114). `codeLens` (default true) is the lines above procedures - Run test, Debug test, a count of uses; off, none are drawn and no count is asked of the host. `minimap` (default true, #283) is the minimap in every editor group; `ui.minimap` gives each group's laid-out width, 0 when hidden, and `editorAction` with `id=xlide.toggleMinimap` is the palette's Toggle Minimap. `vimMode` (default false) gives the code editors Vim's modes and keys (#173); `ui.vim` says which mode `editorZoom` (default 100, held to 50 through 300, #201) is the size of the code text as a percentage of 13 pixels, in the code editors and the designer's markup; the dialog's field is "Editor zoom", the status bar shows it, and `settings-bite.mjs` reads the size off the drawn lines. `uiFontSize` (default 12, held to 9 through 20, #202) is the size of the text everywhere else, in pixels: the host applies it as the browser's zoom factor on the editor's page and the Object Browser's, so rows, icons and dialogs scale with the text, while the code text and a form on the designer's canvas are divided by the same factor and keep their size; the dialog's field is "Interface text size". |
| `update` | `update({action, feed})` | the self-updater, one brain with the Check for updates dialog. Bare, the state - `phase`, `installed`, the newest release once a check has answered, the download's progress and verified `path`, the started installer's `pid` and `exitCode`. `action=check` asks the feed and judges the answer against the running build, `install` downloads (refused while up to date), verifies by length and SHA-256 and stops at `ready` for the dialog's question, `proceed` answers yes and starts the installer (told to close the Office applications and open this one again), `skip` declines the version, `notes` opens the release page, `cancel` stops a download; each answers the state at once, so poll the bare call for the outcome. `feed` (debug builds) points it at a loopback feed of the harness's own and `action=reset` returns to idle, which is how `update.mjs` drives the whole path without GitHub or a real installer. The dialog's own buttons are pressed with `act("update", {button: "install"})`, and the question's with `button: "proceed"` or `"close"`. The suite's stand-in installer is `whoami.exe`, which refuses the flags and exits 1: that exit code is the suite's proof they were handed over, and no host is closed |
| `undoRename` | `undoRename()` | puts the last rename back, across every module it touched. Answers `{undone, from, to, modules, stopped}` - read `stopped`, because an undo can restore four modules and be refused the fifth, which leaves the project in neither state. It is the SHIM's undo, not the context-menu item; drive the item with `act("editorAction", {id: "xlide.undoRename"})` |
| `breakpoints` | `breakpoints()` / `breakpointsIn(project)` | what is set, per module AND workbook, and the mode. The record follows each WRITE of a module the way the editor's own breakpoints do - a line replaced in place keeps its breakpoint, a deleted line loses it, lines below a window move with it - so between a keystroke and its write-back the lines read as the editor numbers them, and `breakpoint` writes pending edits first (#84) |
| `type` | `type(text)` | types through the keyboard pipeline: smart Enter, comment continuation, auto-indent |
| `mark` | `mark(text)` | a labelled line in the log, and the offset to read back from |
| `outline` | `outline(module, project)` | a module's procedures, from the analyzer, with its Enums and Types under the kinds `Enum` and `Type` (#92); filter on the kind for procedures only |
| `attributes` | `attributes(module, {project})` / `attributesApply(module, {project})` / `attributesRemove(module, kind, {project, target, occurrence})` | the attribute annotations, the saved module's hidden attributes, and the drift between them; apply re-imports the module with the annotated attributes written, remove takes one away |
| `agent` | `agent()` / `agentRoutes()` / `agentRoute(name)` / `agentExamples()` | the api explaining itself: identity and HOST (excel/word/powerpoint), the route table as data, one route's detail, runnable recipes. The discovery file's `agent` URL points here, so an agent handed that file is one GET from the whole surface |
| `model` | `model(type)` | what the language service knows about this host's object model: the type inventory bare, one type's members when named. `known:false` with a note in a host with no model yet |
| `analyzer` | `analyzer()` | the analyzer's whole rule catalogue: codes, severities, categories, evidence kinds, and MS-VBAL authorities |
| `project` | `project(project)` | what the VBA project CONTAINS: components, kinds, line counts, panes, and for a CLASS its `predeclaredId`. That last one is `Attribute VB_PredeclaredId`, which the object model has no property for and a code pane never shows - it is read out of the SAVED package on disk, and it is what decides whether `Ticket.ChangeTest` compiles or reports. `true`/`false`/`null`, and null is a class the saved file cannot answer for (one added since the last save), which is the state that keeps the analyzer silent. `references` is the project's type libraries - `name`, `guid`, `broken` - which is the OTHER fact a finding depends on and the text does not carry: `Dim wd As Word.Application` is correct in a project that references Word and `missing-library-reference` in one that does not. A reference to ANOTHER VBA PROJECT (an .xlam, a Word template) has an empty `guid`, `project: true` and the referenced file in `path`; when that file is one of the open projects its Public names are defined in this one (#207). `referencesComplete` says whether every reference was read, which is when their names are sent and `Dim c As ADODB.Connection` without ADO is reported; a document component's `documentType` (`worksheet`, `chart`, `workbook`, `document`, or null) is what decides `member-exists-in-base-class` |
| `reference` | `addReference(module, line, {project, column})` | gives the project the library a `missing-library-reference` finding names, by applying the quick fix on that finding. Adding a reference is not a text edit - it writes a record into the project - so it travels as a command the host performs, and this is the same path the lightbulb takes. Answers `{ok, library, guid, added}`. The findings move on their own afterwards: nothing in any module's text changed, which is exactly why both sameness gates compare the reference set |
| `console` | `console(last)` | what the page said to itself |
| `dialogs` | `dialogs()` | what is standing, with its TEXT. Needs no host thread |
| `dismiss` | `dismiss(button, caption)` | presses a button by name. Will press OK if asked |
| `userform` | `userforms(action, caption)` | the RUNNING forms' captions; `"close"` posts the X's own close. Needs no host thread, so it answers whatever the host thread is in |
| `doctor` | `doctor()` | the start-of-session checklist |
| `sessions` | `sessions()` | every live session on this machine: pid, host, which one is answering - the fleet the inside door's `@` prefix addresses |
| `tests` | `tests({ action, module, test, file, timeoutMs })` | the VBA test runner, one brain with the Tests pane, over EVERY open file. Bare `tests()` lists each file with its own support state and test count, plus every discovered test and its latest outcome; `install` writes/updates `XlideAssert` (per file - the runner calls it inside the file it runs); `run` (optionally scoped by `file`, `module` or `test`) waits for the whole run and answers a row per test; `runFailed` reruns the red set, narrowed by `module`/`file`; `debug` runs one test untrapped so breakpoints stop in the debugger. `ranAt` says when the last run finished. Give `run` a `timeoutMs` that covers the suite being run |
| `documents` | `documents()` | what the surface holds TEXT for |
| `eval` | `ask(script)` / `eval(script)` | runs script in the page. **Prefer `ask`** |
| `guard` | `guard(on, {forget})` | the dialog guard, and what it has cleared |
| `history` | `history()` | every request served, as a replayable script |
| `immediate` | `immediate(text)` / `immediate()` | evaluates a line and answers WHAT IT CAME TO; without text, reads the window |
| `inspect` | `inspect(selector, {styles, rules, max})` | boxes, classes, computed styles, winning rules |
| `journal` | `journal(lines)` | one capture of a whole moment |
| `drainfinalizers` | `drainFinalizers()` | forces a collection and WAITS for the finalizers, so a leaked COM wrapper fails at the operation that leaked it rather than minutes later. A bisecting tool, not a health check |
| `layout` | `layout()` / `resetLayout()` | the arrangement; and putting it back |
| `locals` | `locals()` | the Locals panel |
| `log` | `log({since, match, max, waitMs})` / `waitForLog(match)` | the shim log; BLOCKS with `waitMs` |
| `messages` | `messages(last)` | page traffic, both directions |
| `module` | `readModule(name, project, {live})` / `writeModule(name, text, project)` / `scratchModuleStands()` | through the session's own reader and writer; `live` reads what the surface holds, unwritten. A write the editor refuses throws rather than answering ok. The route looks a module up by its exact name, the Immediate evaluator's scratch module included, which is how `scratchModuleStands()` asks for it |
| `perf` | `perf({reset})` / `engineCosts()` | placement and marshal durations, and the ANALYZER's cost per method |
| `placement` | `placement()` | forces a placement pass |
| `problems` | `problems(module)` | the analyzer's findings; each carries `tag`, `unnecessary` on code the module does not need, which the editor fades rather than underlines |
| `reload` | `reload({waitMs})` | reloads the page and waits for it |
| `state` | `state(timeout)` | shown module, mode, handles, rects, DevTools port; whether the frame is on screen; the Object Browser palette open, visible, and wearing an icon (`paletteIcon`) |
| `stats` | `stats()` | uptime, memory, handles, GC, placement and marshal counters, the COM WRAPPER counts - and the marshal lane's own eyes: `laneHolder` names the route whose work is ON the host thread right now (null when free) and `laneHeldMs` how long it has held; `marshalQueueDepth`/`marshalLastDrainMs`/`marshalLastEnqueueMs` are the layer under it - what is WAITING and whether the drain is running at all. Both served without the host thread, which is the point (#12: seed 2009959200 reads holder null AND depth 0 AND both ages climbing together through a four-minute jam - the marshal machinery is idle, so the freeze is upstream of it). A lane hold past five seconds also writes itself into the log |
| `trip` | `trip("pagecall", {n})` / `tripCaret()` | times what a person waits for, ACROSS the boundary |
| `ui` | `ui()` | the surface as the page describes it: tabs, tree, panes, dialogs, caret |
| `watches` | `watches()` | the Watch panel |
| `windows` | `windows()` | every editor window |
| `menus` | `menus(path)` | the editor's own menus with their ids, `suppressed` on each; `menus([900])` is the composed xlide menu and the real control behind each position |
| `analysis` | `analysis({rule, severity, module, line, code, project})` | machine-wide rule overrides (guarded by the analyzer's own `allowed` list, persisted in user-space settings.json) and the inline suppression writer - one mechanism with the rules modal, the problems menu and the lightbulb |
| `bars` | `bars(name)` | every control carrying ONE command - its bar, whether that bar is on screen, whether that copy is enabled - with the active project's live `mode` beside the `publishedMode` the page was told |
| `native` | `native({text})` / `inSync()` / `parityAll()` | the HOST's own panes, caret and CONTENT, under the surface |
| `engine` | `engineSource(module, {text})` | what the ENGINE is holding for a module, against what the surface holds, and with `text` what the quick lane holds (`quickLane`, `quickHolds`, `quickContent`) |

Also on the client, built from those: `waitUntilResponsive()` and `ask()`.

### Grouped by what you would drive it for

### Looking

| Want | Call |
| --- | --- |
| Is this session sane | `doctor()` |
| What is shown, and where the windows are | `state()`, `windows()` |
| What the surface holds TEXT for | `documents()` |
| **What the surface LOOKS like: tabs, tree, panes, dialogs, caret** | **`ui()`** |
| The whole arrangement: docks, groups, tabs, sizes | `layout()` |
| A module's text, through the session's own reader | `readModule(name, project)` |
| Whether the Immediate evaluator's scratch module stands, which no component list shows | `scratchModuleStands()` |
| The analyzer's findings | `problems(module)` |
| Locals, Watches | `locals()`, `watches()` |
| What the page said to itself | `console()` |
| Page traffic both directions | `messages()` |
| The shim log, optionally BLOCKING until a line appears | `log({ match, waitMs })` |
| One capture of a whole moment | `journal()` |
| A picture of the window | `capture("frame")` |
| A picture of the form the RUNTIME painted | `capture("form", "Quarter Entry")` |

### Doing

| Want | Call |
| --- | --- |
| Put the caret somewhere, opening the module first | `caret(line, { module, column, project })` |
| Run an editor command by name | `command("compile")`, `command("run")` … |
| Set, clear or toggle a breakpoint | `breakpoint(module, line, { state })` |
| Evaluate in the Immediate window, and read the answer | `immediate(text)` |
| Evaluate AT A BREAKPOINT, in the stopped scope | `immediate(text)` - same route, different engine underneath (#21) |
| Read the Immediate window as it stands | `immediate()` |
| The Immediate window and Watch panel, end to end | `node tools\harness\immediate-watch.mjs` |
| Break-mode evaluation, end to end | `node tools\harness\native-immediate.mjs` |
| The Immediate PANEL, typed into the page, with a line that will not compile (#30) | `node tools\harness\immediate-panel.mjs` |
| Type into the panel's entry line: a one-line code editor, so `setValue` and `submit` rather than a value and a synthetic Enter, which the editor ignores | `ask("xlideBridge.shell.immediateInput.setValue('? 1'); xlideBridge.shell.immediateInput.submit()")` |
| The entry line's completions, quick info and call tips, in design and in break mode (#97) | `ask("xlideBridge.requestImmediateCompletions('? Application.', 14)")`, or `node tools\harness\immediate-completions.mjs` |
| Does a closer typed over the one Smart Enter wrote leave one - `endif` above an inserted `End If` - while nested blocks and a closer edited by hand keep theirs | `node tools\harness\closer-typeover.mjs` |
| Does a committed line read as the VBE rewrote it - `x = 1 + 2` for `x=1+2`, a string closed, `1#` for `1.0` - once the caret leaves it, and never while the caret is on it | `node tools\harness\commit-rewrite.mjs` |
| Do the toolbar's Bookmarks group and the Bookmarks pane work by pointer and keys - the group's hover, click and keyboard, the pane's rows, Delete, Clear All, its file filter, and a closed module's marks (#111) | `node tools\harness\bookmarks-pane.mjs`, in a session with two or more files open (the gate's three-file group) |
| Does text that runs out of room keep to one line, end in an ellipsis and say the rest on hover (#193). Squeezes the page, reads a finding's message as the line boxes the browser laid out, hovers it with a real `pointerover` and reads the `title` | `node tools\harness\overflow-tips.mjs` |
| Is a quick fix the engine tried and would not stand behind withheld from the lightbulb and from the Problems pane's right-click, with its reason in `withheld` (#187) | `node tools\harness\fix-dry-run.mjs` |
| Are the Public names of a referenced VBA project defined in the project that references it, and do its findings follow the library's code when only the library changes (#207) | `node tools\harness\referenced-projects.mjs` (makes, references and deletes its own library workbook) |
| Does the editor come back when the add-in is unloaded and loaded again in the Add-In Manager, in the same Excel (#209) | `node tools\harness\addin-reconnect.mjs` (workbook VBA clears and sets the add-in's `Connect`, so it needs Trust access to the VBA project object model, and says so and stops without it) |
| Does the code zoom follow Ctrl+wheel, Ctrl+=, Ctrl+- and Ctrl+0 sent as real input, and the status bar's minus, plus and list of levels, on the bar, on the drawn lines and in the settings file (#201) | `node tools\harness\editor-zoom.mjs` |
| Does the interface text size scale everything outside the code - on the editor's page and the Object Browser's - while the code text and a form on the canvas keep their size and nothing spills out of the window, at 9, 16 and 20 (#202) | `node tools\harness\ui-text-size.mjs` |
| Does every Theme choice, each color theme and the three high contrast choices included (#265), reach the page, the code editor, the title bar and the Object Browser under both Windows modes, is the Theme list in its sections, does the light surface hold AA contrast (#114), the Changes pane included with a change written into it so its summary, a picked row with its diff and the accepted line are read, is that one pane AA in dark as well, and is a name typed into the Rename Symbol box readable in both themes (#128) | `node tools\harness\theme.mjs`; the scheme is emulated through DevTools, so Windows' own mode is untouched, and the developer's choice and the module the suite changed are put back; it presses Accept, which stays pressed for the session |
| Can the import and export dialog and the Source Control pane be read, in both themes, in the states their own suites build - a changed module picked with its comparison beside it; rows, a picked row with its comparison and an opened commit | `module-sync.mjs` and `scm.mjs` each read their surface where they already have it on screen, through `tools\harness\contrast.mjs`: the reading `theme.mjs` takes, every text run under one root held to WCAG AA against its composited ground. Scoped to the surface and taking in what is scrolled out of view, so the window's size does not change the answer; each reading says how many runs it took in, so a reading of nothing shows; and the developer's Theme is put back |
| Does hiding the minimap hide it in every editor group, in a group split off afterwards and after a reload, from the palette, the settings dialog and the route alike | `node tools\harness\minimap.mjs`; it adds a module of its own and removes it, leaves one group, and puts the developer's switch back |
| Are the lenses above procedures drawn where they are planned, is a count the number the references list shows, does it follow a use added in another module, does pressing one run the test or open the list, does the switch take them away, and can they be read in both themes | `node tools\harness\lenses.mjs`; it writes two modules of its own and removes them, installs the tests' support module as `test-runner.mjs` does, and puts the developer's switch back |
| Are the module's four copies one text - the page's model, the host's shadow, the engine's mirror and the workbook - through a respace by the VBE, a multi-range edit, an outside change while typing, a stale edit and a length tripwire (#105) | `node tools\harness\text-mirror.mjs`; one module by hand: `engineSource(module, { text: true })`, `readModule(module, project, { live: true })` and `readModule(module, project)` |
| Press a REAL key in the page - Enter, Up, Down - through the DevTools protocol, so it runs through Monaco's keybinding service as a person's key does; `act("press")` types the newline directly and cannot see a binding that steals the key (#103) | `node tools\harness\editor-keys.mjs` (`Input.dispatchKeyEvent` on the `xlide editor` page target, through `page-keys.mjs`: `pageKeyboard(page).press("d")`, `.press("[", { ctrl: true })`, `.type("ciw")`, keys named as a US keyboard has them. The host's own keys - F5, F8, F9, Ctrl+S - sit in front of the page and are not reached this way; use `api.command`) |
| Does Vim mode work as keys (#173) - off until asked for, normal-mode keys that move and type nothing in the page or the project, an edit and its undo reaching the project's module, insert mode and Escape, `.` repeating what was typed and not the respelling, the Ctrl keys divided as `vimkeys.ts` says, the `/` and `:` lines, `:w` and `:q`, the status line read in both themes, and off putting it all back | `node tools\harness\vim.mjs`; it writes a module of its own and removes it, saves the project it runs against (`:w` is the host's Save), and puts the developer's switch back |
| Does a code tab's unsaved dot follow the saved text around a save - the first edit after one, that edit taken back while the project still reads as unsaved, a second edit, and the save that clears it | `node tools\harness\unsaved-dot.mjs`; typed as keys, because the defect it holds off lived between a key and its write-back. It saves the project it runs against, with `Helper` as it found it |
| Write a module through the session's writer | `writeModule(name, text, project)` |
| Does the project compile, errors as DATA | `compile()` |
| **Close a tab, click the tree, send a chord, open a dialog** | **`act(name, args)`** |
| Drive the OPEN sync dialog: press apply/close/all/none/export/import, tick a row, type the folder, point it at a project | `act("syncDialog", { press })` / `{ tick, on }` / `{ folder }` / `{ project }`; read it back on `ui.sync`, which carries `project` and `projects` |
| Drive the Source Control pane: press refresh/commit/undo/export/import/fetch/pull/push/blame, or the empty states' init/abort/browse/use/identity, or the remote line's remote, or the comparison head's open/restore (restore presses the confirm too); tick a row, type the message, open a row's comparison, a commit, or a file under an opened commit, pick a branch (a remote's as `origin/name`), make one through New branch..., type the identity, type the remote URL, point it at a file, put the divider at a width | `act("scmPane", { press })` / `{ tick, on }` / `{ message }` / `{ module }` / `{ commit }` / `{ commit, module }` / `{ branch }` / `{ create }` / `{ name, email }` / `{ url }` / `{ file }` / `{ width }`; a press answers `did: false` when the control is not on screen or is disabled; read it back on `ui.scm`, whose `listWidth` is the rows' width as the divider leaves it and whose `undoable` and `undoBlocked` say whether the head's Undo is live and why not |
| Paint blame at the end of every committed line of the active module, or take it away | `act("blame", { which: "toggle" })`, `on`, `off`; read it back on `ui.blame`: `on`, `lines`, `uncommitted`, and `painted`, the decorations actually on the model, because the reading and the paint are two claims |
| Read the lenses above the active module's procedures, and press one | `ui.lenses`: `planned` (kind, line, procedure, and `title`, null until the host has answered a count), `drawn` (what the editor put on screen, by line) and `countsAsked`; `act("lens", { line, title })` presses the drawn one, `line` being the procedure's header line and `title` what it says or part of it - `"references"` finds `"3 references"`. A lens off screen is planned and not drawn, and cannot be pressed until its line is revealed |
| Close a HIDDEN pane's native window, the host-originated direction | `pane("closeNative", { module, project })` |
| Check that the page's own activations cannot outrun the host | `node tools\harness\fallback-activation.mjs` |
| Put the Object Browser palette away (the summons is `command("objectBrowser")`) | `paletteHide()` |
| Close the editor window, the developer's own X click | `frame("close")`, then poll `state().frameVisible` |
| Bring the editor window back | `frame("show")` |
| Drive a cancelled shutdown and watch the session revive | `session("cancelledShutdown")`, then re-`discover()` for the revived port |
| Does a Save As in Excel leave a CLOSED editor closed (#190). Brings the Immediate panel forward, closes the editor with SC_CLOSE, saves the workbook under a new name in the temp folder and reads the frame; it renames the session's workbook, so nothing shares the session after it | `powershell -NoProfile -ExecutionPolicy Bypass -File tools\harness\Test-SaveAsKeepsEditorClosed.ps1` |
| Run script in the page | `ask(script)` - see the trap below |
| Reload the page and wait for it | `reload()` |
| Put the arrangement back | `resetLayout()` |

> **The window routes are posted where the gesture is posted.** `frame("close")` answers before
> the pump delivers SC_CLOSE, so its reply says posted and the outcome is read off
> `state().frameVisible` - the same rule as every posted effect on this door. `frame("show")`
> and `paletteHide()` are synchronous and their replies are the outcome. The follow contracts
> ride along: closing the frame takes a visible palette down with it, showing the frame does
> NOT bring the palette back - it returns only when summoned - and the summons brings back the
> SAME palette, its page kept. `window-routes.mjs` in the gate holds all of it, the last by a
> mark it sets on the palette's page before the close (`eval(script, "palette")`) and reads
> after the summons, because a palette rebuilt by the summons would be just as visible, and
> blank. The palette's icon belongs to its window and is read back off it as
> `state().paletteIcon`; `objbrowser-live-probe.mjs` checks it. These were the live leg of
> `Test-ObjectBrowser.ps1`, which hid the editor through `Application.VBE` and so needed the
> trust setting. That leg is retired, and the file keeps its seams and headless page legs.

> **A tab list is answered, and an answer can arrive late.** Every `setModules` in `messages()`
> carries a `revision`. Two of the page's activations are its own rather than the developer's:
> the tab it falls back to when a list closes the one on screen, and what it shows when a list
> names nothing active. Each carries `answering`, the revision of the list it answers. The host
> takes one only while that list is current, and otherwise logs `surface: activate X was the
> page's answer to tab list N, and list M has gone out since; left alone`. The developer's own
> activations carry no `answering` and are always taken. The reason: closing a pane sends a list
> naming nothing for a beat, and the page's answer to it used to reach the host after the host
> had moved on - after it had added a class and shown it - and was obeyed, taking the surface
> back to the module before (2026-09-22). `fallback-activation.mjs` holds it, holding the page's
> thread for a moment so that its answers are late on purpose, and drives the rule through the
> bridge directly.

> **The panel and `immediate(text)` take one path, and differ in who answers the box.** Both run
> the line on the host thread and watch it from a pool thread (`AddInSession.Immediate.cs`). The
> door answers a box its line raises, because nobody is at the screen for it, and its reply
> carries the box's words. The panel leaves the box for the developer, as the editor's own
> Immediate window does, since it may be their own MsgBox. Once they answer a compile error, the
> panel clears the stop the line left in the scratch module and shows the box's words. A line
> that stops at the developer's own breakpoint is left to them, and the next line evaluates in
> the stopped scope while the first is still suspended beneath it (native-immediate.mjs holds
> it); only a second scratch procedure above a suspended one is refused. It used to
> run the line inside the page's message handler, and WebView2 never re-enters a callback: a
> stopped line held every later page message, Reset and Break included (#30). To raise a box the
> way a developer does, press Enter from the page at least 2.75 seconds after your last request.
> The door takes any dialog that appears within that window of a request (its watch delays,
> 250 + 750 + 1750ms) for the request's own, and clears it at the next one. Watch the box with
> `dialogs()`, which never needs the host thread. `immediate-panel.mjs` does all of this, and
> asks `scratchModuleStands()` whether the scratch module is gone. Every component list the door
> answers leaves it out on purpose, so a list says it is gone while VBA sits stopped inside it;
> the helper asks the `module` route for it by name. native-immediate.mjs asked a list, and its
> check could not fail until it moved to the helper.

### The surface, asked and driven

Two routes, and they replace almost every DOM script a probe used to carry.

```js
const ui = await api.ui();
ui.workspace.groups[0].tabs;      // module, project, LABEL as drawn, active, dirty, problems
ui.workspace.groups[0].recent;    // the MRU stack a close falls back through
ui.explorer.projects;            // expanded, and each module's unfolded state, folder and procedures
ui.explorer.projects[0].folders; // every folder the '@Folder annotations make: path, expanded, modules
ui.explorer.unfolded;             // the accordion's one open module, and its workbook
ui.explorer.view;                 // "tree", "type", or "folders": which layout the pane is showing
ui.explorer.currentProcedure;     // the procedure row wearing the caret's mark, or null
ui.statusProcedure;               // "Sub Recalculate", "(Declarations)", or "" - the bar's third readout
ui.dialogs;                       // settings, help, sponsors, references, object browser
ui.waiting.documents;             // text asked for and not yet arrived
ui.focus;                         // model, line, column, and whether the editor has the keyboard
ui.emptyViewShown;                // a DIFFERENT question from having no tabs
ui.properties;                    // the Properties panel: component, kind, and every row it draws
ui.statusNotice;                  // what the status line is saying, "" when it is saying nothing
ui.statusPosition;                // the bar's caret readout, "Ln 4, Col 7" - the developer's own
                                  // answer to where a Run would land, so hold it to the native caret
ui.statusModule;                  // the bar's module name
ui.currentLine;                   // the line the current-statement marker is on, null when none -
                                  // the one thing on screen claiming to say where execution is,
                                  // and read from the DECORATION rather than the number last sent
ui.search;                        // open, query, scope, regex, invalid, matches, current
ui.sync;                          // the sync dialog while open, null otherwise: direction, folder,
                                  // mode, busy, status, and every row with its tick - the statuses
                                  // in the same vocabulary the sync route's plan speaks
ui.bookmarks;                     // the marked lines of the model on screen
ui.bookmarksPane;                 // the Bookmarks pane: file (its filter, null = every file), files
                                  // (what the filter offers; [] while one file is open), and rows,
                                  // the marks it shows as {project, module, line, text}; a closed
                                  // module's stay listed
ui.longTasks;                     // main-thread stalls over 50ms, worst first

await api.act("closeActive");
await api.act("closeEmptyGroup");   // the close control on an empty editor group a saved split
                                    //   brought back. ui.workspace.groups[n].closable says which
                                    //   groups have one; { index } picks among them
await api.act("answerCloseConfirm", { answer: "discard" });   // the unsaved-changes box
await api.act("search", { query: "Recalculate", scope: "project", run: "findAll" });
ui.search.scopedMatches;          // the project/workbook answer. `matches` is MODULE SCOPE ONLY
await api.act("bookmark", { which: "toggle" });   // `do` is reserved for the action name
await api.act("bookmarksPane", { row: 0, press: "goto" });  // a click on the pane's row; "remove"
                                                //   is Delete on it, { press: "clear" } the bar's
                                                //   Clear All (Clear File while narrowed). `row`
                                                //   indexes ui.bookmarksPane.rows
await api.act("bookmarksPane", { file: "TestFixture.xlsm" });  // the bar's file filter; "all"
                                                //   shows every file again
await api.act("format");                        // Format Module; {selection: true} for the selection
await api.act("changesPane", { press: "refresh" });   // refresh, snapshot, accept, rail
await api.act("changesPane", { round: 3, module: "Ledger" });  // open one module's comparison
await api.act("changesPane", { file: "Ledger.xlsm" });  // point it at another open file
await api.act("changesPane", { expand: true });         // the comparison, full size; false closes it
await api.act("changesPane", { round: 3, module: "Ledger", in: "full" });  // pick from the card's
                                                //   own rail, not the pane's list: two controls
                                                //   onto one comparison, and driving one says
                                                //   nothing about the other
await api.act("changesPane", { press: "rail" }); // fold the card's snapshot rail away, or back
await api.act("scmPane", { press: "refresh" });  // refresh, commit, export, import, fetch, pull,
                                                //   push, blame: the pane's buttons; init, abort,
                                                //   browse, use, identity: the empty states';
                                                //   open, restore: the comparison head's
await api.act("scmPane", { tick: "Ledger", on: true });        // tick a Changes row for the commit
await api.act("scmPane", { message: "taught Ledger dates" });  // the commit message
await api.act("scmPane", { module: "Ledger" });  // open a row's comparison against the branch head
await api.act("scmPane", { commit: "abc1234" }); // open a commit to the modules it touched
await api.act("scmPane", { commit: "abc1234", module: "Ledger" });  // a file under an opened commit
await api.act("scmPane", { branch: "feature" }); // pick a branch through the select: a checkout
await api.act("scmPane", { branch: "origin/feature" });  // a remote's: a local branch tracking it
await api.act("scmPane", { create: "feature/dates" });   // New branch... and its card: cut from the head
await api.act("scmPane", { press: "undo" });     // the head commit's Undo: back one commit, message in the box
await api.act("scmPane", { name: "Ada", email: "ada@example.com" });  // type the identity inputs
await api.act("scmPane", { width: 320 });        // the rows' width, as a drag of the divider leaves it
await api.act("scmPane", { url: "https://github.com/ada/book.git" });  // type the remote URL;
                                                //   press remote attaches or re-points origin
await api.act("blame", { which: "toggle" });     // the editor's blame layer: toggle, on, off
await api.act("lens", { line: 12, title: "Run test" });    // press a lens above a procedure's
                                                //   header line; "references" presses its count
await api.act("toolbar", { group: "bookmarks" });    // open a command group as a hover does;
                                                //   data.rows: the commands its rows offer
await api.act("toolbar", { command: "xlide.bookmark.next" });  // a grouped command: its group
                                                //   opens and the row is clicked, as by hand
await api.act("toolbar", { command: "openSettings" });  // most commands are rows under a face:
                                                //   stopped, find, lines, bookmarks, folding, more.
                                                //   A command in the stopped group answers
                                                //   did: false outside a break, as its greyed face
                                                //   would. Never click a row by selector: it is
                                                //   only in the page while its group is open
await api.act("snippets");                       // the developer's code snippets (#256), as a list
await api.act("snippets", { set: JSON.stringify([{ keyword: "rst", description: "", body: "Dim $1" }]) });
await api.act("snippets", { accept: "rst" });    // types the keyword, opens the completion list,
                                                //   accepts its row; did:false when it is not offered.
                                                //   The list is per user: put back what you found
await api.act("toolbar", { command: "openAgent" });  // the agent card: the api's own switch
await api.act("agentCard", { press: "toggle" }); // OPENS OR SHUTS THE API DOOR, for real, and
                                                //   writes the choice to the settings file. The
                                                //   `off` direction cuts the connection you are
                                                //   driving it over: nothing can turn it back on
                                                //   through the door, which is the point of it
await api.act("agentCard", { press: "copy" });  // copy, close are the other two
ui.agent;                         // the card while it stands, null otherwise: whether the api is
                                  // on, and the instruction text exactly as a developer would
                                  // paste it - read from the box, not rebuilt from the same inputs
ui.changes.full;                  // whether the comparison is up full size
ui.changes.fullChoices;           // snapshots the card's rail offers; 0 when it is down
ui.changes.railUp;                // whether the rail is showing
ui.changes.railWidth;             // how wide it was left, in px; 0 when folded away
ui.changes.behind;                // the log has moved on since these counts were read
ui.changes.total;                 // rounds the log HOLDS. The `changes` route stops at
                                  //   `limit` (200 by default), so this is how a reader
                                  //   tells the newest 200 from all of them
ui.scm;                           // the Source Control pane: project, state, detail, folder,
                                  //   repository, branch, upstream, branches, dirty, files, rows,
                                  //   ticked, outside, commits (each with its files and whether
                                  //   it is open), conflicts, lastCommit, suggestedMessage,
                                  //   showing, message, busy, behind, blameOn; null until the
                                  //   pane is built
ui.blame;                         // the editor's blame layer for the active model: on, lines,
                                  //   uncommitted, painted (decorations actually on the model),
                                  //   refused (the host's last refusal, which turned it off)
ui.lenses;                        // the lenses above procedures in the active editor: planned
                                  //   (kind, line, procedure, title - null until answered), drawn
                                  //   (line, titles - read off the screen), countsAsked (round
                                  //   trips to the host for counts since the page loaded)
ui.vim;                           // Vim mode as the status bar shows it: enabled, mode ("normal",
                                  //   "insert", "visual", "visual line", "visual block",
                                  //   "replace"), keys (a half-typed command), label, prompt (the
                                  //   : or / line's text, null when closed), notice
// Headless, the demo page answers `scm` with state noGit; served as /index.html?scm=1 it holds a
// fake repository - rows, a Folder row, commits, diff and show rows, blame, a commit, an import,
// a checkout refused while dirty, and a past-version tab - so the pane can be driven without
// a host (tools/harness/page-probe.mjs, from PowerShell). Served as /index.html?scm=noFolder
// it answers git present and no folder chosen, suggesting a folder long enough that the "Use"
// button draws it shortened from the middle (scm-folder-page-probe.mjs).
await api.act("dock", { pane: "properties", side: "bottom" });  // panes, through the method a
                                                //   real drop calls; resetLayout() puts it back
await api.act("backspace", { times: 1 });       // the one key `type` cannot send; takes back a
                                                // whole indent level in leading whitespace

// IntelliSense and the squiggles, at a word or a position
await api.act("hover", { word: "Recalculate" });
await api.act("completions", { line: 7, column: 12 });
await api.act("quickFixes", { word: "Recalcualte" });
// -> data: what the lightbulb shows there; withheld: each refactoring it asked the engine about
//    and did not offer, {title, refused}, in the planner's own words. It reads the editor's own
//    caret and selection, as the bulb does, so place them with caret() or act("select") first.
await api.act("timeFeature", { what: "codeActions", line: 7, column: 12, n: 10 }); // the bulb's cost, timed in the page
await api.act("definition", { word: "Recalculate" });   // where F12 would go, caret unmoved
await api.act("references", { word: "Recalculate" });   // the list Find All References would show
// -> data rows carry `kind`: read | write | readwrite, classified by the analyzer from the
//    statement each occurrence sits in (a declaration writes what it introduces; both sides of
//    `total = total + 1` come back as separate rows, write and read). A ByRef argument position
//    stays a read on purpose: the write claim would need call-site resolution.
await api.act("references", { word: "Recalculate", open: 1 });  // and LEAVE the dialog standing,
                                                //   as Shift+F12 does; ui.dialogs then sees it
await api.act("rename", { word: "Recalculate", newName: "Recompute" });  // CHANGES STATE
await api.undoRename();                                 // and puts it back

await api.act("select", { startLine: 9, endLine: 14 });  // whole lines; `clear: 1` unselects
await api.act("select", { startLine: 6, startColumn: 17, endLine: 6, endColumn: 26 });  // part of a line: an expression
// -> the door could not make a selection at all until Extract Method needed one: `caret` moves
//    the caret and selects nothing, and dragging is a gesture no request can perform. Anything
//    that depends on there BEING a selection - the lightbulb's refactoring entry, for one - had
//    no way to be set up.

// EXTRACT METHOD, the first refactoring beyond rename. Selects those lines, runs the same editor
// action the right-click menu and the lightbulb run, types the name into the dialog that opens
// and presses Extract - the menu path, not a back door, so a passing check has driven the menu.
await api.act("extractMethod", { startLine: 9, endLine: 14, name: "SumPositiveColumn" });
// -> { did: true, detail: "extracted SumPositiveColumn" }, and the module now holds a Private
//    procedure below the one the lines came from, with the selection replaced by the call. The
//    signature is worked out from the analyzer's reference kinds: read before written inside is a
//    ByVal parameter, written inside and read after is the result (or a ByRef parameter when its
//    type cannot be returned without Set), written inside and read nowhere else moves its Dim.
// -> { did: false, detail: "The selection jumps to 'Fail', which is outside it. ..." } when it
//    declines - and it declines rather than change what the code means. The refusal is the
//    DIALOG's wording, because that is what a developer would be reading; `ui.extract` carries it
//    while the dialog stands, and `act("extractDialog", {press: "cancel"})` takes it down.
await api.act("undo");                          // Ctrl+Z puts an extraction back, like a rename

// IMPLEMENT INTERFACE. Writes the IFace_Member stub for every member the class on screen promised
// with Implements and has not written. No dialog and no name: the members, their names and their
// signatures all belong to the interface.
await api.act("implementInterface", { interfaceName: "IStore" });   // omit it for every interface
// -> { did: true, detail: "implemented 5 member(s) of IStore",
//      data: { interfaces: ["IStore"], added: ["IStore_Count", "IStore_Count", "IStore_Save", ...] } }
//    Each signature is COPIED from the interface's own source rather than rebuilt, because a
//    signature that does not match does not compile and VBA's message names the member rather
//    than the difference. A public field of the interface becomes a Property Get and a Let (or a
//    Set, for a type VBA would assign with one). Every body raises: an empty stub compiles, does
//    nothing, and is indistinguishable from a member that legitimately does nothing.
// -> { did: false, detail: "'Store' already implements every member of 'IStore'." } when there is
//    nothing left to write, which is the answer for asking twice.

// ENCAPSULATE FIELD. A public module variable becomes a private one behind a property pair.
await api.act("encapsulateField", { fieldName: "Label" });
// -> { did: true, detail: "Label is now a property over m_Label",
//      data: { field: "Label", backingField: "m_Label",
//              accessors: ["Property Get Label", "Property Let Label"] } }
//    NOTHING OUTSIDE THE MODULE IS REWRITTEN, which is what makes this one safe: the property
//    keeps the variable's name, so `held.Label = "x"` now calls Property Let and every module
//    that used the field goes on compiling untouched. An Object field gets a Property Set
//    instead, because VBA assigns one with Set.
// -> refused for a Const, a WithEvents variable, an array, a declaration shared with another
//    name, a variable that is already Private, or a name a procedure already has.

// EXTRACT VARIABLE. A selected expression given a name, declared above the statement it came from.
await api.act("extractVariable", { startLine: 6, startColumn: 17, endLine: 6, endColumn: 26, name: "scaled" });
// -> { did: true, detail: "extracted scaled" }, and the module holds
//        Dim scaled As Double
//        scaled = total * 3
//        Debug.Print scaled
//    COLUMNS, because an expression is part of a line - this is the one refactoring here whose
//    selection is not whole lines. The declared type and whether the assignment needs `Set` are
//    the ANALYZER's answers, not this product's: `New Collection` comes back
//    `Dim items As Collection` / `Set items = New Collection`, and getting that wrong is a line
//    that does not compile.
// -> { did: false, detail: "'total *' is not a whole expression. ..." } for half an expression,
//    for the target of an assignment, and for a name already declared in the procedure.

// INLINE VARIABLE, its pair: the local goes and every use takes its value.
await api.act("inlineVariable", { word: "limit" });
// -> { did: true, detail: "limit is now 10, in 2 use(s)" }
//    ONLY AN ATOMIC VALUE - a literal, or a name with its member chain. In VBA `Foo (x)` passes
//    by value where `Foo x` passes by reference, so an inliner that adds brackets for precedence
//    changes how every call site binds; an atomic value never needs them. It also settles
//    evaluation count, since reading a literal or a name has no side effect.
// -> refused for an expression that would need brackets, a call (which would be made once per
//    use), a variable assigned more than once or read before it is assigned, a parameter, and a
//    Const.

// MOVE TO MODULE, the first of these to write more than one module.
await api.act("moveToModule", { line: 7, column: 5, targetModule: "Helpers" });
// -> { did: true, detail: "moved into Helpers" }, and three modules can change: the one losing
//    the procedure, the one gaining it, and any holding a QUALIFIED call - `Source.Travel`
//    becomes `Helpers.Travel`. An unqualified `Travel` is left alone, because VBA resolves it
//    across the project and goes on finding it.
// -> refused when the procedure uses anything Private to the module it would leave, naming what
//    would be stranded; when the target already declares the name, is not a standard module, or
//    does not exist; and for an event handler, which is bound by its name.

// INTRODUCE PARAMETER, the other one that writes across modules.
await api.act("introduceParameter", { word: "rate" });
// -> { did: true, detail: "rate is a parameter of Post; 2 call site(s) pass 1.2" }
//    The local's declaration and assignment go, `ByVal rate As Double` joins the signature at the
//    end, and every caller - in this module and any other - gains the argument. A call with
//    parentheses takes it inside them; an empty list takes it alone; a call using NAMED arguments
//    is left alone, because adding a positional one changes what VBA binds where.
// -> refused when the value names anything a caller cannot see - a local, a parameter, something
//    Private to the module - and for an event handler, a Const, and a local assigned more than
//    once or never.
await api.act("undo");                          // so does plain undo, which is what Ctrl+Z runs:
//   while the last rename is still the next thing to undo in the module on screen, undo means
//   the HOST's reversal across every module it touched. Type one character first and undo takes
//   that character back instead, in the order it was done.
await api.at("Recalculate");                    // colour as painted, and the markers on it
// -> { word, rendered, tokenClass: "mtk4", colour: "rgb(156, 220, 254)", squiggles: [{severity, ...}] }
//
// A SQUIGGLE'S SEVERITY IS THE PAGE'S WORD, NOT THE HOST'S. The `problems` route answers with the
// analyzer's own vocabulary, whose third severity is `information`; a squiggle answers monaco's,
// where it is `info`. The page translates on the way in, so a driver comparing the two reads
// `information` from the route and `info` off the line, for the same finding. They disagreed
// silently until 2026-09-19: the page's marker map knew only `info` and drew everything else as
// an ERROR, which put red squiggles under every unused variable and every
// `event-handler-module-scope` (lessons.md 88).
//
// `word` matches case-insensitively, because VBA does: the host RECASES identifiers on write, so
// `total = 1` comes back `Total = 1` and a case-sensitive lookup misses a word that is on screen.
// It matches a WHOLE word, on monaco's own separators. It was a substring search until
// 2026-08-30, which found the `i` inside `Option` and answered about that instead - so a loop
// variable, of all things, was the one kind of name it could not be asked about.
//
// A COLOUR ONLY EXISTS FOR A LINE THAT IS ON SCREEN. Monaco builds spans for the viewport and
// nothing else, and the viewport is however much height the open docks left the editor - so
// reading by line number reads null for the far half of any module long enough, and null is
// also what an unpainted word answers. `rendered` tells them apart; reveal to fix the first.
//
// AND A LINE ON SCREEN CAN STILL BE WAITING FOR ITS COLOUR. When the project's words change, the
// page rebuilds its tokenizer, every open model's tokens are reset, and the visible lines are
// drawn uncoloured until monaco tokenizes them again: about 150ms, measured 2026-09-23. A word
// read in that window answers `tokenClass: "mtk1"` and the default foreground
// `rgb(212, 212, 212)`. No rule paints a word that class, so read again until it goes, as
// colouring.mjs does; the 0.20.1 gate read `Debug` inside the window and failed a correct rule.
//
// A LINE A COMMENT CARRIES ON TO IS THE COMMENT'S COLOUR. A comment ending in ` _` runs on through
// the next line, as the VBE reads it, so that line paints as comment text whatever it spells;
// colouring.mjs compares it with the comment's own colour, and ui/editor/test/tokenizer.mjs holds
// the rule through monaco's lexer (2026-09-23).
await api.act("reveal", { line: 22 });          // -> { did, detail, data: { firstVisible, lastVisible } }
await api.revealing({ line: 22, column: 5 });   // the two in one: `at` with the scroll done for it
```

> **These call the provider objects monaco calls**, with the arguments monaco passes, so they
> answer what the developer's editor would answer - including the refusal every provider opens
> with, that it will not answer for anything but the host-active module.
>
> That is the prime heuristic at work: **an api action must leave, and must report, the state the
> same action through the UI would.** The first version of these four called the bridge request
> underneath the providers instead, skipping that refusal, and reported hover healthy through a
> whole session in which hover was dead on screen (2026-08-08). Coverage that agrees with the code
> and disagrees with the product is worse than none.
>
> When IntelliSense is reported dead, the gate is still worth checking directly - it says WHY in
> one comparison, `ui.focus.model` against `ui.focus.host.model`:
>
> ```bash
> node -e "import('./tools/harness/xlide-api.mjs').then(async m => { const u = await (await m.open({})).ui(); console.log(u.focus.model === u.focus.host?.model ? 'providers answer' : 'PROVIDERS SILENT: ' + u.focus.model + ' vs ' + u.focus.host?.model); })"
> ```
>
> **A wait for a module to be shown asks the same two things, by the whole address.** A model's
> address is `xlide:/<workbook>/<module>`, and with two workbooks open that hold one module name,
> a wait for it to END in `/Helpers` is satisfied by either - and by a page showing one while it
> believes the host has the other. rename-features waited that way, and made on purpose that state
> passed its wait and got the refusal the 0.20.0 gate met once (2026-09-23). It waits for
> `focus.model` and `focus.host.model` to both name the workbook's module now. When they disagree,
> `api.pane("open", ...)` on the host-active module brings the page back, and a refused rename
> puts `page: rename: refused ...` in the host's log, naming the model refused, the module the last
> tab list named active and in which list, and what the active editor holds.

```js
await api.act("expandProject", { project: "TwinFixture.xlsm", open: true });
await api.act("unfoldModule", { module: "Helpers" });

// THE HIDDEN ATTRIBUTES, through their annotations. What the code says, what the saved module
// carries, and the drift the Problems pane files; then the write, which re-imports the module.
const attributes = await api.attributes("Registry", { project: "AttributesFixture.xlsm" });
attributes.drift;                                   // annotation-not-applied and friends, by line
await api.attributesApply("Registry", { project: "AttributesFixture.xlsm" });
await api.attributesRemove("Registry", "PredeclaredId", { project: "AttributesFixture.xlsm" });
await api.act("explorerView", { view: "folders" });   // a settings change: poll ui.explorer.view
await api.act("explorerSort", { sort: "kind" });      // code | name | kind, through the header's select: poll ui.explorer.sort
await api.act("codeBar");                              // the Object and Procedure lists above the active code editor (#101)
await api.act("codeBar", { object: "Worksheet" });     // goes to Worksheet_SelectionChange, writing it when absent, as the native list does
await api.act("codeBar", { object: "Worksheet", procedure: "Change" });  // an event: its handler, written when missing
await api.act("expandFolder", { project: "FolderFixture.xlsm", path: "Accounts.Ledger", open: false });
await api.act("key", { code: "KeyW", ctrl: true, target: "document" });
await api.act("closeDialogs");

// WHEN THE SCREEN IS BLANK, one question. `doctor` names the cause rather than the silence:
// boot.js installs ahead of the bundle, so a module that throws on load is caught and pushed to
// the host before anything asks.
await api.doctor();
// -> findings: ["the page never reported a build stamp because it THREW while loading:
//               UNCAUGHT: ReferenceError: ... at editor.js:1:7"]
await api.console({ last: 20 });   // the same ring, readable out of a page that never booted

// AN EMPTY `dialogs` IS TWO DIFFERENT ANSWERS. Read `recentlyCleared` with it, or a dialog the
// guard cancelled a second ago is indistinguishable from an action that did nothing.
await api.dialogs();
// -> { dialogs: [], heartbeatAgeMs: 31, recentlyCleared: ["Macros: &Macro Name:"] }

// THE MENUS, the editor's own, with the ids the suppression table is written in.
await api.menus();          // the bar: File, Edit, View ... each with `suppressed`
await api.menus([8]);       // one menu's items
await api.menus([900]);     // the composed xlide menu, and the real id behind each position

// WHY A COMMAND IS GREY. `command` answers one word, and a command sits in several places at
// once - Reset is on six of them, and every toolbar the editor came with is hidden under this
// surface. So a refusal was the opinion of whichever hidden copy the lookup met first.
await api.bars("reset");
// -> { places: [{ bar: "Debug", barVisible: false, enabled: true, state: 0 }, ...],
//      enabledCount: 6, activeProject: "VBAProject", mode: 1, publishedMode: "break",
//      modeError: null }
// enabledCount 0 is the editor really refusing. `mode` disagreeing with `publishedMode` is a
// page told something that stopped being true - the debug poll swallows its own failures.

// AND `state` IS HOW EXCEL'S DESIGN MODE IS READ. -1 is a pressed toggle. While it is pressed
// nothing runs at all, Reset/Break/Step Out are greyed on every bar, and the project still
// reports design - so `debugMode` alone cannot tell that state from an idle one.
await api.bars("designMode");   // -> places[].state === -1 means the host is in design mode
// Pressing it while stopped DISCARDS the break. The editor says so on screen and in the log.

// The tree's right-click menus, and the one destructive thing on them.
await api.act("treeMenu", { module: "Helpers" });        // -> detail is the menu, " | " separated
await api.act("treeMenu", { project: "TwinFixture.xlsm" });   // the project row's menu instead
await api.act("treeAdd", { project: "TwinFixture.xlsm" });    // the row's green plus: the three kinds
await api.act("menuBar");                                // the wrench: the editor's own dialogs
await api.act("chooseMenuItem", { label: "Remove" });    // pointerup, which is what a menu listens for
await api.act("answerRemoveConfirm", { answer: "remove" });   // or "cancel"

// THE PRODUCT'S RENAME, which is not `component action=rename`. This one renames the component
// AND every mention of it; that one is the bare setter and leaves the mentions behind.
await api.act("renameModule", { module: "Helpers", newName: "Support" });
// -> renamed Helpers to Support: 4 mention(s) in 2 module(s) [Runner, Consumer]

// ANY EDITOR ACTION, by the id it is registered under. Several features are only an addAction
// reachable from a context menu or a key, and this is how the menu item itself gets driven
// rather than the shim underneath it.
await api.act("editorAction", { id: "xlide.undoRename" });   // the Undo Rename context-menu item
// -> ran xlide.undoRename
```

> **`treeMenu` needs the row to exist**, and a collapsed workbook has no component rows at all, so
> `expandProject` comes first or the answer is `did: false` saying exactly that. It names the row
> case-insensitively for the usual reason: the editor recases identifiers, so the spelling a script
> holds may not be the spelling the tree is showing.
>
> **Removing a component asks first, and the question is the product's, not a browser confirm.**
> `chooseMenuItem` with `Remove` raises it and changes nothing; `answerRemoveConfirm` is what
> decides. Cancel is the answer an unrecognised one gets, and Cancel is what holds focus while the
> box is up. There is no route that removes a component without the question - `component` below
> is the one that skips it, and it is a fixture primitive.

`act` answers `{did, detail}`. **`did: false` is an answer, not a failure** - closing a tab when
nothing is open, expanding a workbook that is not there. Scripts that treat it as a throw stop
distinguishing it from a broken door.

**Searching outside module scope takes two steps, because it does for a person too.** Typing
raises an `input` event and the only handler for it searches when the scope is `module`; every
other scope waits for Find All or Enter. So `act("search", {query, scope: "project"})` types and
searches nothing, and `run` is the press:

```js
await api.act("search", { query: "Recalculate", scope: "project", run: "findAll" });
await api.waitFor("the project search to answer", async () =>
  (await api.ui()).search.scopedMatches >= 0);          // -1 until the host answers

// Replace All rewrites text across every module of the project. Nothing could trigger it before
// 2026-08-11, which made it the least-covered destructive operation in the product.
await api.act("search", { query: "Recalculate", scope: "project",
                          replacement: "Recalc", run: "replaceAll" });
(await api.ui()).search.scopedReplaced;

// `regex: 1` presses the `.*` toggle. A query or a replacement may hold line breaks; in a
// pattern's replacement `$1`, `$&`, `$$`, `\n` and `\t` are worked out per match (#259).
await api.act("search", { query: "Dim (\\w+) As Long\\n\\s+\\1 = 0", scope: "project", regex: 1,
                          replacement: "Dim $1 As Long", run: "replaceAll" });
(await api.ui()).search.invalid;   // true when the query is a pattern that does not parse;
                                   // nothing was asked of the host and nothing was replaced
```

**The Properties panel writes real component state**, and it is the shim's only property-write
path into the object model. It had no route, no act, no snapshot field and no suite until
2026-08-11 - the last user-visible surface with no api presence in either direction.

```js
await api.pane("open", { module: "Helpers" });   // opening selects it, as the tree does
(await api.ui()).properties;                     // { component, kind, round, rows: [...] }

// (Name) RENAMES THE COMPONENT. There is no undo behind this.
await api.act("editProperty", { name: "(Name)", value: "Support" });
// -> { did: true, detail: 'Support.(Name) is "Support"' }
```

It answers the host's outcome rather than the post. The panel's controls set the row as they
send it, so reading the value back proves only that it was asked for; the act waits for the host
to republish - which it does whether it applied the write or refused it - before comparing. A
refusal answers `did: false` with the value the row actually holds and whatever the status line
said. That distinction is not theoretical: the first version of this act reported
`set to "not a legal name"` for a name VBA cannot store.

**A colour row reads `#rrggbb`**, and a SYSTEM colour reads by name, because `&H8000000F&` is a
question - what does this machine call a button face - and answering it with the RGB it resolves
to today would freeze that answer into the form. The write takes any of the four spellings, and
the swatch opens xlide's own picker:

```js
await api.act("designerSelect", { module: "EntryForm", control: "OkButton" });
(await api.ui()).properties.rows.find((r) => r.name === "BackColor");
// -> { name: "BackColor", value: "Button Face", swatch: "#f0f0f0", ... }

await api.act("editProperty", { name: "BackColor", value: "#ff8000" });   // and #rrggbb writes
await api.act("colourPicker", { property: "BackColor" });                 // opens on the row
await api.act("colourPicker", { choose: "Highlight" });                   // or a palette #rrggbb
```

The palette is generated from a ramp rather than written down, so read `.colour-swatch` values
and pick one of those instead of naming a hex a suite believes is in the grid.

**A FONT row is a picker too**, and its list is measured the same way the system colours are:

```js
(await api.ui()).properties.rows.find((r) => r.name === "Font.Name");
// -> { name: "Font.Name", value: "Tahoma", options: ["8514oem", "Agency FB", ... ] }   274 here
await api.act("editProperty", { name: "Font.Name", value: "Courier New" });
```

`options` is GDI's own family enumeration, once per session, sorted, without the `@`-prefixed
vertical variants; `Font.Size` carries the usual ramp, which is written down because a point size
is a number rather than a capability. Both stay typeable, so a face this machine does not have
still writes - which is why a probe should pick FROM `options` rather than naming a font, exactly
as it picks a palette colour from the swatches. The markup's `FontName` completes from the same
list, and each suggestion answers `replaces`, the columns accepting it would rewrite: a face
offered where a string is already open takes the quotes with it.

**`projectId` means two different things, and one of them used to be silently wrong.**

```js
await api.project();            // { project: "VBAProject", projectId: "RenameFixture.xlsm" }   <- a DISPLAY name
(await api.projects()).projects;  // [{ project: "RenameFixture.xlsm", projectId: "f:\\...\\renamefixture.xlsm" }]  <- a PATH
await api.projectHolding("Helpers");  // the projects() shape, so its projectId is a PATH too
```

Every route taking a `project` argument used to accept only the display name. An unmatched value
resolves to null and the caller falls back to whichever workbook answers first, so with two
workbooks each holding a `Helpers`, `readModule("Helpers", twin.projectId)` returned the OTHER
workbook's copy and `pane open` opened the wrong module and answered `ran: true`. The route built
to answer "which workbook holds this" produced an argument the routes could not take.

Since 2026-08-11 all three forms resolve - display name, full path, and COM identity - so anything
the api hands you can be handed back, and **a named workbook that resolves to nothing is now an
error** rather than a different workbook. Six routes used to end in `?? _shownProject` or
`?? ActiveVBProject`, so a misspelling was answered confidently about whatever was in front:

```js
await api.readModule("Helpers", "NoSuchBook.xlsm");
// -> throws: no open workbook answers to 'NoSuchBook.xlsm'. Open: RenameFixture.xlsm, TwinFixture.xlsm
```

Omitting `project` still means "the one on screen", which is the right default and the common case.
Only a name that was given and did not land is refused. **The field names are still inconsistent** and are left that
way deliberately, because renaming a field breaks every caller that was right about the old one.
Prefer `api.project().projectId` for the single-workbook case and pass `projects()[n].project` when
you mean a specific workbook by name.

**This is not covered by the gate.** Every live suite opens one workbook, and with one workbook
open the wrong-workbook fallback is indistinguishable from the right answer. `surface-walk.mjs` is
the two-workbook probe and it is not in the gate either.

**Boolean arguments take `1/true/yes/on` or `0/false/no/off`**, and anything else is the route's
default. Worth knowing because it was not true until 2026-08-11: most flags treated everything
except the literal `0` as true, so `api.perf({ reset: false })` would have cleared the counters if
the client had ever passed the word.

**Read the right count.** `search.matches` and `search.current` come from the live decorations in
the current model, which is a different engine from the host search the other scopes use - they
are 0 and -1 whenever the scope is not `module`, however many matches the panel is showing.
`scopedMatches` is the other scopes' answer, and it is -1 before the host has replied, which is a
different state from having found nothing. A probe that read `matches` after a project search saw
zero and agreed with an action that had searched nothing: the driver and the observer failed in
the same direction, which is the one shape of gap a passing test cannot distinguish from success.

**`ui.statusNotice` is where a declined action explains itself**, and it is worth asserting on:
the whole point of a decline is that the developer is told why, and until 2026-08-11 the status
bar was in no snapshot, so every one of those explanations was untestable. Two kinds of notice go
there. Most clear themselves after five seconds. A HELD one stays until the condition ends - the
only one today is the engine's cold start, which holds "Starting analysis..." from the moment the
surface is usable until the engine connects, about 2.8 seconds later (lesson 64). A held notice
that never clears is a real defect and this field is how a suite would catch it.

> **Closing a module with unsaved changes does not close it.** The host asks the page to confirm,
> and a Save / Don't Save / Cancel box stands until something answers. `closeActive` reports
> `did: false` and names what is standing; `answerCloseConfirm` gets past it. This is worth
> knowing before writing any close loop: five closes in a row once reported success five times
> while the tab never moved (2026-08-07).

> **Why these exist.** Both replace a habit that cost more than any product defect here. Reading
> the surface with `querySelectorAll` measures the RENDER and calls it the state, and a stale
> render is the bug worth catching; `ui()` reports from the fields the render reads. Driving the
> surface with synthesised events guesses which ones the handlers listen for, and guesses wrong
> silently: the tab close box arms at `pointerdown` and fires at `pointerup`, so `.click()` on it
> does nothing whatsoever and the probe reports a working feature broken (2026-08-07).
>
> If a question needs a DOM script twice, it belongs in `ui/editor/src/devsurface.ts`.

### Parity with the native editor

```js
await api.native();          // the host's active pane, its caret, and every pane it holds open
await api.inSync();          // one boolean over native, surface and page
await api.engineSource(m);   // and what the ANALYZER is holding, which is a third copy again
```

> **A feature that touches the editor is not fully tested until it validates this.** The surface
> COVERS the host's code panes; it does not replace them. Run, Step, Compile and
> ToggleBreakpoint all act on the **native active code pane and the caret inside it**, not on the
> page - so a page showing one module while the native pane holds another is a Run that executes
> where the developer is not looking and a breakpoint on the wrong line, with nothing on screen
> to say so.
>
> **Parity means the CONTENT matches, not the names.** A surface holding an empty document for a
> module the host has 42 lines of passes every name comparison there is, and shows a blank
> editor - which is exactly how the first one was found. Both texts are reduced the same way in
> the shim, so a changed character registers and the host's CRLF does not; `native({text: true})`
> carries both texts for the run that fails.
>
> Every check in this repo read the page and the workbook and never the panes below, until
> 2026-08-08. It is an invariant in the surface walk now, checked after every step, and the
> rename and debugger suites assert it after every state change.

**There is a THIRD copy, and it is the one findings are measured in.** The engine keeps its own
live text per module, fed by the page's edits, and prefers it over the copy the project was
seeded with whenever a request does not carry a source. Nothing could see that copy until
`engineSource()`, and while it could not be seen, a squiggle drawn in the wrong place had no way
of being attributed to the side that had drifted. Ask it whenever a finding lands somewhere the
text does not agree with.

```bash
node tools\harness\debugger-features.mjs   # the run-and-stop cycle, parity at every stage
node tools\harness\locals-hidden-rows.mjs  # Locals rows below an expanded object, and their depths
node tools\harness\format-positions.mjs    # where a squiggle lands after Format Module
node tools\harness\three-copies.mjs        # all three, after every operation that touches a module
node tools\harness\analysis-freshness.mjs  # findings stay true while the work behind them is skipped
node tools\harness\inline-comments-live.mjs # suppression directives and ''' docs on the live surface
node tools\harness\analysis-rules-live.mjs  # rule overrides, the catalog, the inline writer, a fix's own text
```

### Inline suppression directives and `'''` doc comments

Both are the shared analyzer's, defined upstream (xlide_vscode's
`docs/xlide_vba_analysis_suppression_comments.md` and its `src/analyzer/docs/` model), and both
are wholly INLINE - ordinary comments in the module, no sidecar files, which is the rule for this
library. This product ships no sidecar metadata loader at all.

```vba
' @xlide-analysis-disable-next-line undeclared-variable -- reason after two dashes
missing1 = 1                          ' suppressed; scopes: -file, -next-member, -line,
                                      ' -next-line, -block/-enable-block; codes or `all`

''' <summary>Doubles a count.</summary>
''' <param name="n">how many to start from</param>
Public Function Twice(ByVal n As Long) As Long
```

From the door, suppression is observable as the FINDINGS moving: `problems()` loses the row when a
directive lands, keeps it (plus an `analysis-suppression-directive` row) when the directive is
malformed or names an unknown code, and `act("quickFixes", { line, column })` offers
`Suppress '<code>' on next line` at any finding.
`act("problemFixes", { module, workbook, line, column })` is the Problems pane's right-click: the
same fixes the lightbulb offers at that finding, by title, for a module the page holds text for;
with `title` it runs the one named (attributes.mjs runs the predeclare fix from Uses' finding this
way). The docs ride the `documentation` field through
hover, completion and signature help - `act("hover", { line, column })` answers Monaco's own
rendering, summary and `<param>` text included. Held by `engine/test/inline-comments.mjs`
(headless, every scope and the applied fix) and `inline-comments-live.mjs` above.

**Stacking all three on one member** - a suppression directive, a `'''` doc block, and a
`' @xlide-test` directive - works in ANY order since upstream c67487a (xlide_vscode#53, fixed
2026-08-28). It did not always: the doc scanner took only a contiguous `'''` block immediately
above the member, so xlide's own other directives between the block and the `Sub` silently
detached the docs, and the 2026-08-27 five-order matrix found exactly one order all three
survived (suppression, test directive, doc block last). The scan reads through xlide's grammar
now - a doc block above the directives, or threaded between them, still reaches hover, and
split `'''` fragments around a directive merge into one voice. `engine/test/inline-comments.mjs`
pins the tolerance in both re-ordered shapes; a red there is the tolerance regressing upstream.

```vba
''' <summary>Documented, suppressed, and a test - in whichever order reads best.</summary>
' @xlide-analysis-disable-next-member event-handler-module-scope -- pinned by a suite
' @xlide-test tags="smoke"
Public Sub Workbook_Open()
```

The machine-wide layer sits beside the inline one. `analysis()` lists every rule with the moves
the analyzer permits and what stands on this machine;
`analysis({ rule: "option-explicit-missing", severity: "off" })` turns a rule off for this user
everywhere (persisted in `%LOCALAPPDATA%\xlide_vbide\settings.json`, `severity: "default"`
clears); `analysis({ module, line, code })` writes the inline directive from outside, exactly as
the problems pane's right-click does. The UI's three entry points - the toolbar's Analyzer rules
dialog, the problems row's menu, and the lightbulb's "Turn off '<code>' on this machine" - all
run the identical host mechanism. Held by `engine/test/rule-overrides.mjs` and
`analysis-rules-live.mjs`, which also runs `Add Option Explicit` from the finding and reads the
module back from the HOST: a fix's text reaches a module through the page, the recase behind it
and the write, and only what the host ends up holding is what compiles (lessons.md 83).

### Work that is skipped, and how to see that it was skipped

A pass no longer re-analyses what has not moved. Two layers decide: the shim leaves a PROJECT
alone when no module's text has changed since it was seeded, and the engine answers a MODULE from
its last analysis when both the module's text and the project facts it depends on are unchanged.
Editing one line of a small module in a 17,000-line project went from 476ms of analyzer time to
34ms, and a completion asked during that pass went from 332ms to 64ms (2026-08-08).

Both layers are visible from here:

```js
await api.perf({ reset: true });          // forget, so what follows is what this provoked
await api.writeModule("Small", text);     // provoke a pass
await api.engineCosts();                  // what the analyzer was actually asked to do
```

`engineCosts()` returning nothing at all after a write-back is the project skip: no seed, no
diagnostics. A diagnostics row whose `calls` matches the module count but whose `totalMs` is a
few dozen is the engine's memo: every module was asked, most answered from the last pass.

The log says which projects were left alone:

```bash
node tools\harness\xlide-api.mjs log "finding(s) stand"
```

The trap to know about: a module's findings depend on more than its own text. Change a
procedure's SIGNATURE in one module and every call to it elsewhere is right or wrong for a new
reason, with none of those modules having been touched. That is what the engine's facts
comparison is for, and `analysis-freshness.mjs` is the check that it works. With the comparison
removed the suite reports zero findings where it should report one, which is the only way to know
a check of this kind is worth having.

### The COM wrappers, which killed Excel four times before anyone counted them

```js
const s = await api.stats();
s.comWrappersLive;                                 // returns to its resting level, always
s.comWrappersGivenBack - s.comWrappersDisposed;    // must be ZERO, always
await api.drainFinalizers();                       // makes a leak fail NOW, at the operation
```

**The second line is the one that matters, and it is newer than the first.** Given back and
actually released are counted separately because for the whole life of this product they were not
the same: the release was `(wrapper as IDisposable)?.Dispose()`, the wrapper is a `ComObject`, and
`ComObject` does not implement `IDisposable`. The cast failed silently, the counter incremented
anyway, and every wrapper ever taken went to the finalizer thread. `comWrappersLive` read a
perfectly balanced 13 throughout. See [com-wrapper-release.md](com-wrapper-release.md).

`drainFinalizers()` forces a collection and waits, so a wrapper that was leaked fails at the
operation that leaked it rather than minutes later in a stack that names nothing. Run an
operation, call it, and if it does not answer, that operation is the one.

Every automation object this product touches is wrapped, and **the wrapper takes its own
reference** on top of the one the shim holds. A wrapper that is never disposed is given back by
the FINALIZER THREAD instead, and the editor's objects are apartment-threaded: releasing one from
that thread is an access violation the runtime cannot throw, so it FailFasts and ends Excel.

It also surfaces late and in the wrong place. On 2026-08-07 one missing `Dispose` was reported
four times as three different faults, blamed on `ntdll` twice, on `VBE7.DLL` once, and on this
library once, hours apart, and nothing connected them until a stack finally named
`ComObject.Finalize`. See [lessons.md](lessons.md) entry 36.

```bash
node tools\harness\com-leak.mjs        # every route, many rounds, wrappers AND handles
node tools\harness\com-leak.mjs 40     # more rounds, for a slower leak
```

`ComRuntime.TakeWrapper` and `GiveBackWrapper` are the only two doors and each does its own
counting, so a caller cannot dispose without counting or count without disposing. On a build with
the defect restored deliberately a single `project()` call leaks **441** wrappers and every row
fails; on a good build every row is flat.

35 rows: every read route, the `assert` predicates (which reach the debugger's own objects), and
the STATE-CHANGING routes, each paired with its own undo so the fixture comes back and the suite
can be run twice. The state-changers were excluded at first and should not have been: they do the
most COM work of anything here, so a guarantee that skips them is not a guarantee.

**That two-way check is the only reason the instrument is worth having**: the first two attempts
at measuring this both passed on the broken build, and both were deleted. One of them was a route
that forced a collection and drained the finalizers, which reported completely clean with 8,734
leaked wrappers pending.

Handles ride along, reported per row and judged once over the rows together. Per row they are
unjudgeable: Excel opens and closes handles constantly and this product is a guest in its process,
so a row's delta is mostly Excel. Taking the floor of four samples cut the swing from plus or
minus 19 to mostly zero, and what was left still tripped a per-round threshold on rows that cannot
leak, picking DIFFERENT rows on consecutive runs. Across 250 operations a leak of even one handle
each is hundreds while the churn is tens, and that is a judgement worth making. The verdict sums
the rows and sets the largest one aside, because a one-time jump of about 350 handles turns up in
a different place each run - inside one row, or between rows in none of them - and only growth a
row saw can be this product's; the aggregate is still printed beside it.

### When the host dies, the harness says why

```js
await whyDidItDie();   // and every failed call appends this by itself
```

A probe whose host has gone reports `fetch failed` and `ECONNREFUSED`, which is the shape of the
failure and not its cause. Windows knows the cause. On 2026-08-07 three crashes were read as
unrelated instabilities across an afternoon because nobody thought to look, and one line from the
fourth explained all four. Now `open()` and every route call ask, and print the faulting module,
the exception code, and **the managed stack when there is one**, which is the frame naming this
product's own code rather than whichever library noticed the damage.

Run against `DebugFixture.xlsm` (`tools\New-DebugFixture.ps1`), the only fixture that **compiles**.
The rename fixture deliberately does not and the language fixture carries a module of deliberate
defects, so pressing Run on either raises a modal and tests the dialog guard instead of the
debugger. The suite sets a breakpoint, runs, and checks that the native pane is on the stopped
module at the stopped LINE, that the Locals panel holds the procedure's variables with the values
assigned before the stop, and that Step Over advances the native caret. It leaves break mode with a
Reset whatever happens: a session left stopped blocks everything after it.

```bash
node tools\harness\step-into-features.mjs   # the HOST moving, and the page following
```

The other direction of parity, and the one a developer actually meets. Everything else drives
through the api and asks whether the native panes keep up; this steps INTO a procedure in another
module, so the **debugger** activates a module the page was not showing and never asked for. The
page has to open a tab and follow, or you step into a procedure and watch a different module's
code.

The native panes are covered by the surface, so a user cannot click one - which makes the
debugger the realistic driver of this direction, and the only one worth testing. Measured: the
native pane crosses to `Helper`, the page follows, a tab appears, all three agree, every open
module's content still matches, and the Locals panel shows the new frame's `value` and `prefix`.

```bash
node tools\harness
ename-features.mjs   # rename and definition, with parity at each step
```

Rename is the one feature here that rewrites the developer's code, and it had no api at all
until 2026-08-08. The suite covers what the fixture was built for: a qualified call follows, a
bare call that two modules could own is **left alone**, a module whose name merely begins the
same way is untouched, and `undoRename` puts every module back.

### The language features, against real receivers

```bash
tools\New-LanguageFixture.ps1              # builds LanguageFixture.xlsm
node tools\harness\language-features.mjs   # the dot menu, by receiver kind
```

The fixture carries a form (`EntryForm`, one TextBox) named from every module kind the project
has - a standard module, a class, another form, ThisWorkbook and Sheet1, each in both
spellings - and the suite walks that cross-form matrix (#77, upstream xlide_vscode#22). Its
negative half - a member the form does not have is a finding, the empty form's included -
landed with xlide_vscode#26 (2026-08-19). The fixture's forms go in through
`build-fixture.mjs`'s `forms` plan field: the component through the door, each control through
the designer route, code-behind like any module.

The rename fixture is shaped for renaming: one method on one class, and a project that
deliberately does not compile. That makes it the wrong workbook for asking what IntelliSense
offers, because a receiver with one member proves almost nothing and a project full of errors
buries the one error a quick-fix test wants to see. `LanguageFixture.xlsm` is shaped for these
questions instead:

| module | what it is for |
| --- | --- |
| `Gadget` | a class with a Sub, a Function, two `Property Get`s, a `Let`, and a **Private** Sub that must never appear in another module's menu |
| `Shapes` | an `Enum` and a user-defined `Type`, which resolve by their own paths |
| `Uses` | one receiver per line: class, type, enum, `Application`, `ActiveSheet`, and a call with parameters for signature help |
| `Defects` | the ONLY module with findings, so a quick-fix test sees exactly one |

**Two of its cases fail on purpose.** A project `Type` receiver offers its own name instead of its
fields, and an `Enum` receiver offers nothing. Both are analyzer defects, filed as
[xlide_vscode#11](https://github.com/WilliamSmithEdward/xlide_vscode/issues/11) rather than
patched here. They are left failing rather than deleted: a suite that drops the cases it cannot
pass stops being able to say when they start passing. The script exits 0 for those two and
non-zero for anything else, and announces it if one of them starts working.

### Walking the surface at random

```bash
tools\New-RenameFixture.ps1 -Quiet                 # if artifacts\fixtures is empty
tools\New-TwinFixture.ps1 -Quiet                   # the second workbook, and the point of it
tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\RenameFixture.xlsm,artifacts\fixtures\TwinFixture.xlsm
node tools\harness\surface-walk.mjs --steps 80 --seed 424242
```

Picks each action from a deterministic stream and re-checks every invariant after every step, so
a failure replays from the seed it prints. **Start Excel with two workbooks** - `-Workbook` takes
a list, and they land in one process, which is one session and one door. Half of what this checks
does not exist with a single workbook open.

`artifacts\` is not in the repository, so on a fresh clone both fixtures have to be built first.
`TwinFixture.xlsm` had no generator at all until 2026-08-11 and existed only on the machine it was
first made on: this command, and four examples elsewhere in this document, named a file nobody
else could produce. Its modules collide with `RenameFixture.xlsm`'s by name and differ by body,
which is what makes a mix-up visible - two identical twins would let every check pass while
reading the wrong workbook.

Two details are load-bearing, and both were added after the walk lied about a clean run:

- **The actions are weighted.** Unweighted, there are two ways to close a tab and one to open
  one, so the workspace drains and stays empty: 54 of 70 steps with nothing open at all.
- **It reports the states it reached.** A run that never holds two modules of the same name
  passes every label check vacuously. That line is what found the `pane` route dropping its
  project argument: the walk opened both workbooks' `Helpers`, reported `collision=0`, and was
  right.

### The api's own switch

```bash
node tools\harness\agent-card.mjs        # in the gate: the card as the page draws it
tools\harness\Test-ApiSwitch.ps1         # BY HAND: the door actually shutting
```

The question splits in two, and only half of it can be asked from here. `agent-card.mjs` asks
whether the card reads the door honestly, hands out THIS session's address, and says what
turning the switch on costs. It presses copy and close and never the toggle, which is what
makes it safe in the gate.

The other half cannot be: turning the door off severs the connection every suite drives over.
`Test-ApiSwitch.ps1` asks it from outside the process - is the discovery file gone, is anything
still listening, does the port refuse - and then across a restart, whether a remembered `false`
keeps the door shut in a build that leans open. It restarts Excel twice and puts the setting
back. **It is deliberately not in the gate**: a run that dies partway leaves the door shut, and
the only way back in is the card or the settings file, by hand. Run it when the switch changes.

Both were written with care and run by NOTHING until 2026-08-29 - neither was in the gate, and
no document named either of them, which is the failure mode a suite has when it is invisible.

### Two processes, and the one inside-door name

```bash
tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\TwinFixture.xlsm -Separate
tools\harness\Test-InsideDoorFleet.ps1
```

`-Separate` passes Excel's own `/x`, which is the only way to get a second PROCESS: several
workbooks on one command line are one process, one add-in load and one door, which is usually
the point. Two processes means two registrations of the single inside-door name, and that is
where the fleet behaviour lives.

`Test-InsideDoorFleet.ps1` measures what a force-killed holder does to it: start A, start B in
its own process, ask the name who holds it, kill the holder, then ask again every two seconds.
Measured twice on 2026-08-29, identically - **the first bind after the kill fails with RPC
0x800706BE (it reaches the dead holder), and the live session answers by +2s.** A killed SOLO
session leaves the name clean instead, refusing with `MK_E_UNAVAILABLE` exactly as an
unregistered name does. So the rule for any caller of `GetObject(, "Xlide.Api")` is to retry
once on an RPC failure; there is nothing to sweep, because a dead process's registration is
Windows' to clear and it clears it.

### Letting chaos drive

```bash
copy artifacts\fixtures\LanguageFixture.xlsm artifacts\chaos\ChaosTarget.xlsm
tools\harness\Start-Excel.ps1 -Workbook artifacts\chaos\ChaosTarget.xlsm -Fresh
set XLIDE_CHAOS_PROJECT=ChaosTarget.xlsm
node tools\harness\chaos.mjs                # 300 rounds, a fresh seed, printed for replay
node tools\harness\chaos.mjs --seed=N       # replay one exactly
```

The aggressive sibling of the walk above: seeded random operations, some fired together,
watching for the class of defect a scripted suite structurally cannot find - a crash, a hang,
a wrapper or handle climb over a long walk, an unhandled fault in the log. It found #6. An
individual refusal is not a failure; what is watched lives between rounds, and the summary
counts what landed, what was turned away, and how often the session was found stopped (#7),
stalled (#8) or STUCK (#9).

Two refusals are enforced rather than remembered, both paid for. It runs only against a
target whose NAME says chaos, because it saves the workbook it drives (2026-08-23:
LanguageFixture came back with eight Chaos modules baked in). And it refuses a target that
already HOLDS `Chaos_` modules, because the fresh-copy half of the ritual can silently fail -
a target still open in the old Excel refuses the overwrite - and a stale target boots the next
session into the VBE's own compile-error modal, wedged from the first round (2026-08-28).

Its patience with a dark host thread is four minutes, not forty-five seconds: at 102
components a 65-character write set VBE7 parsing past the old bound, and the session came
back healthy after the walk had declared it dead. A stall that ends is counted and ridden
through; only one that outlasts the editor's real worst chew earns the name hang. After a
CRASH run, clear Excel's Resiliency key and close the recovered workbook before the next
one - the recovery banner reads exactly like a machine trust problem, and it is wreckage.

### Measuring what a person actually waits for

```js
await api.trip("pagecall");   // the floor: a script into the page and back
await api.tripCaret();        // host caret set, to the PAGE agreeing where it is
```

### Where the time actually goes

```js
await api.perf({ reset: true });        // forget, then provoke the slowness
// ... type, hover, open modules, whatever feels slow ...
console.table(await api.engineCosts()); // ranked by total time spent
(await api.ui()).longTasks;             // main-thread stalls over 50ms, worst first
(await api.history()).routeCosts;       // the door's own cost, per route
(await api.perf()).hostReadMs;          // host-thread COM reads of module source, recent ms
(await api.perf()).publishUs;           // one PublishModules pass, recent MICROseconds
```

**`publishUs` is the per-tick strip cost** the audit's B23 said was asserted rather than
measured: PublishModules runs on every poll tick, and its change-key - which is what makes an
unchanged strip send nothing - is built after the pane walk and the per-workbook Saved reads,
because the key contains the dirty flags those reads produce. Microseconds, because the
unchanged pass sits under a millisecond and the ring drops zeros; `publishCount` beside it says
how many passes the samples cover.

**`hostReadMs` is the tab-switch and analysis-pass cost** the surface audit's C7 and C8 name:
every analysis pass, and every pane follow, reads module source over COM on the host thread.
`hostReadCharsLast` and `hostReadFullTransfersLast` size the last read. Measured on the perf
fixture (81,795 lines, 1.88 MB, 7 components) a full read is ~36ms - dominated by the text
transfer, which is why the prescribed line-count skip was not taken: it cannot avoid the transfer
soundly, and for the resync it would MISS the very out-of-surface edits that read exists to catch.
The counter stays so a read that balloons is seen, not felt.

**`engineCosts()` is the one to reach for first.** Every language feature goes down one pipe -
completions, hover, signature help, diagnostics, navigation, rename, semantic tokens, outline -
and that pipe serves **one request at a time**. So each method's latency is two things added
together, and only one is the analyzer's doing:

- **`waitMs`** - queued behind another call. A diagnostics pass over a large module delays every
  keystroke's completion request behind it.
- **`callMs`** - the round trip once on the pipe. This one is the analyzer's.

**There are two engines, and so two pipes (#219).** Completion, hover, signature help, the
as-you-type edits (`canonicalCase`, `smartEnter`, `loopSync`), and since 2026-12-06 Go to
Definition and Find All References go to a second engine process, the quick lane, which never
has a diagnostics pass in front of it. A lens's count goes there too, as background work a hover
may pass. Both processes are sent every
`project/open`, `project/close` and `didChange`, in the same order, so they hold the same projects
and the same text. In `engineCosts()` the quick lane's copy of a seed or a close is its own row,
`project/open (quick lane)`. `engineSource(module, { text: true })` answers `quickLane` (is it up),
`quickHolds` and `quickContent` beside `engineHolds` and `engineContent`: the pairs match or the
lanes have come apart, and `text-mirror.mjs` checks that they do. A quick lane that misses a
change, or whose process dies, is retired for the session with one `[warn]` line (`the quick lane
is retired`), and everything goes down the one pipe as it did before. To see that path, end the
process whose command line carries the pipe named in `engine: quick lane connected on ...`.

A combined figure reports the first as slow completions and sends the hunt at the wrong file.
Nothing measured any of this before 2026-08-07: the features a developer feels most had no
instrument at all.

`longTasks` is the other half. A frame is 16ms; anything over 50ms is a stretch where the surface
answered no key and painted nothing, and **no host counter can see it** - the host thread was fine
throughout.

### Does it still work in a big module?

```bash
tools\New-PerfFixture.ps1                # the same code at 109, 1127, 4502 and 11252 lines
node tools\harness\perf-scaling.mjs
```

A single timing answers the wrong question. What matters is not "is hover fast" but "is hover
still fast in the module I actually work in", and that needs a curve.

Measured 2026-08-08, across **103x the lines**:

| | 109 lines | 11,252 lines |
| --- | --- | --- |
| hover | 0.8ms | 15.3ms |
| completions | 0.6ms | 1.4ms |
| definition | 0.8ms | 15.0ms |
| *of which the analyzer* | *0ms* | *13ms* |

The feature cost IS the analyzer's cost, and it grows sub-linearly. Nothing anywhere near
anything a developer would feel.

> **Two measurements were the instrument, not the product, and finding that out was the whole
> exercise.**
>
> The curve first sat flat at 77ms from 109 lines to 11,252 - a number that will not move is
> usually a number about the harness. The door collects a promise by POLLING and slept a flat
> 40ms before the first poll, so every async route cost the call, the sleep and the poll
> whatever the feature had done underneath. The poll backs off from 2ms now.
>
> Then the page-side figures sat at ~31ms at every size, which is suspiciously two Windows timer
> ticks. It was: work marshalled to the host thread rode `SetTimer(..., 0, 0)`, and a
> zero-elapse timer does not fire immediately - Windows clamps it to the system timer
> resolution, 15.6ms. The shim's own marshal counter read a median of 16ms with samples at 31
> and 47, one two and three ticks. **Every hop to the host thread waited most of a tick, on every
> keystroke, completion, hover and api call.**
>
> A posted message now goes out beside the timer. The timer stays as the guarantee - posted
> app-range messages had never been seen to arrive at this window, which is why it was written
> that way - but they do arrive, and the queue drains at once when they do. Measured after:
> `pagecall` 15.5ms → **0.37ms**, the promise floor 47ms → **15ms**, completions on the largest
> module 31ms → **1.4ms**.
>
> A hover in the developer's editor never crosses the door at all. What they wait for is the last
> column, not the first three.

`bench()` times the page's own work and `perf()` reports the host's. Both have read healthy while
the surface felt slow, because the cost was in the crossing that neither measures. `trip` is wall
clock from asking to observable, so the door's own cost is inside the number, which is why
`pagecall` has to be read alongside the rest. Without it, a 40ms feature and a 40ms door are the
same reading.

> **Why `tripCaret` is a client method and not a route.** A route body runs ON THE HOST THREAD,
> and a message posted to the page is delivered by that same thread's pump. So a route that posts
> and then waits to see the effect waits forever: the post cannot be delivered until the body
> returns. Written as a route, the caret trip sat four seconds a sample and reported that the
> caret never moved, while the identical sequence from outside landed on the first poll
> (2026-08-07). `Thread.Sleep` does not help; it yields the CPU and pumps nothing.
>
> `RunPageScript` survives this because `ExecuteScript`'s answer returns by a path the blocked
> thread still completes. `PostWebMessageAsString` does not. **Anything that observes a POSTED
> effect has to be measured across requests, on the client side of the door.** That applies to
> any future route, not just this one.

### What the editor refuses, and what a refused write used to cost

```bash
node tools\harness\write-rollback.mjs
```

**Restart Excel afterwards.** That is not tidiness, it is the price of the only refusal that can
be provoked on demand: a module pushed past the editor's identifier budget leaves the whole VBE
answering "Insufficient memory to continue the execution of the program" to every attempt to add a
component, for the rest of the session. Removing the offending module does not give the memory
back. This is why the gate runs the probe LAST in its DebugFixture group and nowhere else: the
next thing the gate does is relaunch Excel fresh for the second group, which is the restart the
probe demands. Wired mid-group once, it left every suite behind it unable to add a module
(2026-08-12).

The line ceiling is the limit everyone knows and not the one that bites. Measured 2026-08-09:

| written | what happened |
| --- | --- |
| 65,000 lines of procedures | accepted, and takes the editor some 17s to parse |
| 65,000 module-level constants | **refused at 32,446**, the identifier budget, nowhere near 65,534 lines |
| one line of 200,000 characters | accepted, and silently broken into 197 lines |
| a 60,000-character constant | accepted, broken into 60 |
| a null character | accepted as text |

**The line break is the one that costs code.** The editor holds 1,022 characters in a line.
1,023 and above are taken and split, at 1,023, with no continuation character: a 2,018
character `Debug.Print "aaa..."` became a 1,023 character fragment with an unterminated
string followed by a 995 character one. The module then held something that could not
compile, while the surface still showed the line the developer wrote.

So a line the editor would break is not written at all now, and the complaint names the line
and its length. Refused rather than repaired: a continuation would have to be inserted inside
the developer's expression, and inside a string literal that means splitting the literal and
concatenating it, which is rewriting their code to make it fit. `ModuleText.LongestLine`
carries the number and `Xlide.Vbe.Core.Tests` pins both sides of the boundary.

**Past 65,534 lines the editor faults.** That ceiling is VBA's own and documented; what is not
documented is that the editor does not refuse a 65,535th line. An insert that carried a
64,803-line module to 65,803 faulted its C runtime and took Excel with it (2026-09-09,
[lessons.md](lessons.md) finding 78). A text past the ceiling is refused before the editor sees
it, with the count; `ModuleText.MostLines` carries the number and `write-fidelity.mjs` holds
the refusal.

So a write can be refused at any size, for a reason no line count predicts, and the refusal
arrives partway: **the delete has landed and the add has not.** A module of 2,002 working lines
asked to take a body the editor would not have came back holding 31,956 lines of it, neither
body, and the route replied ok.

The writer keeps the previous text in hand and puts it back now, and returns the editor's own
words instead of only logging them. The copy costs a read of text the write reads back anyway:
3ms of a 1,037ms write at 1,002 lines, 66ms of a 12,594ms write at 40,002. Half a percent, at the
size where losing it hurts most. The line-diff path pays nothing at all, because the lines it
removes are already in hand.

**Import and export act on ONE project, and the dialog says which.** It carries a project select
- hidden when a single file is open, the rule the list panes' file select follows - and sends the
choice with the plan AND with the apply, so what is on screen and what Apply carries out cannot
drift apart. `ui.sync` reads back `project` and `projects`; `act("syncDialog", {project})` points
it elsewhere through the select's own change event.

The `sync` route has always taken `project`, and it is worth naming even when only one file is
open. Leave it out and the host falls back to the SHOWN project. It used to fall back twice and
differently - the plan's identity to the shown project, its modules to the editor's
`ActiveVBProject` - which with two workbooks open are routinely different: seconds after opening
two fixtures side by side, a plan titled `DebugFixture.xlsm` listed `TwinFixture.xlsm`'s six
modules, and applying it would have written one workbook's folder over the other's code
(2026-08-21). `sync-scope.mjs` pins it, and needs two workbooks to ask the question at all:

```bash
node tools\harness\sync-scope.mjs
```

`writeModule` throws on a refusal rather than answering ok. A large write still outlives the
door's three-second budget for the host thread, so a caller writing tens of thousands of lines
reads the line count back rather than trusting the reply either way. `build-fixture.mjs` does.

**What goes in is what the module holds, and proving it needs over 400 lines.** A write under
that goes out as a line diff; above it the whole module is replaced, and only the second path
could reach `CodeModule.AddFromString` - which appends a line reading `()` to the bottom of any
module holding a `Declare` broken over a line continuation:

```vba
Private Declare PtrSafe Function utc_popen Lib "/usr/lib/libc.dylib" Alias "popen" _
    (ByVal utc_Command As String, ByVal utc_Mode As String) As LongPtr
```

Not a rewrite of the statement: a new line of nonsense at the end, which does not compile. It is
the editor's own doing - reproducible in a throwaway workbook with no add-in loaded - and the
same declaration on ONE line is clean, which is why nothing smaller than a real module found it.
Whole-module writes use `InsertLines` for that reason, and drop the blank line the editor leaves
after them. `write-fidelity.mjs` pins it, deliberately with a module big enough to take that path:

```bash
node tools\harness\write-fidelity.mjs
```

### The change log

An agent has been editing this workbook through the door for twenty minutes. What did it change?

The Changes pane answers that: rounds newest first, who wrote each one, what it was called if
anybody said, and one row per module with `+added -removed`. Clicking a row lines the module's
before and after up in the comparison the import dialog draws - the same renderer, from the same
bounded comparison in the host.

**It restores, since 2026-08-30.** The pane shipped show-only and the owner reversed it. What
kept the old rule's substance is that a restore lands as a ROUND: every text it replaces is
recorded first, so the log can always take back its own restores - aim the next restore at the
round before it. The store stays dumb (the log itself still writes nothing); the session does
the writing, through the same hardened `writeModule` every write takes.

```js
await api.changes({ action: "restore", round: 4, by: "claude" });     // the project, to after round 4
await api.changes({ action: "restore", round: 4, module: "Ledger" }); // one module only
await api.changes({ action: "reject", by: "claude" });                // back to the accept mark
// -> { detail, outcomes: [{module, did: written|added|removed|renamed|unchanged|skipped|failed, why}], newRound }
```

The summary rides the same answers:

```js
(await api.changes()).sinceAccept
// -> { files, added, removed, entries: [{module, added, removed}] } - or null when clean
await api.changes({ action: "diff", since: "accept", module: "Ledger" });  // mark vs LIVE text
await api.act("changesPane", { press: "summary" });      // the hybrid button's module list
await api.act("changesPane", { summaryRow: "Ledger" });  // opens it painted in the editor
```

Adds, removals and renames all come back: restoring to before a module existed removes it,
restoring forward re-adds it with its recorded kind and text, and a rename since the boundary is
carried back name and all. The refusals answer in words per module - a stopped debugger, unwritten
edits, a form whose design was never recorded, text the log aged out. Cost: one write per module
that differs, nothing per module that does not, no history replay - 446ms to restore away from a
15,002-line module; restoring forward costs the write itself.

**It is scoped to one file.** Every project keeps its own log, so the pane's file select chooses
between logs rather than filtering one - hidden when a single file is open, the rule the list
panes follow. A file that CLOSES leaves the list and its changes drop out of the pane: the log
stays on disk, because it is a record, but a workbook nobody has open is not something the pane
offers, and the session lets go of it.

**Clicking a module's row** lines its before and after up beside the list, and the expand control
in that header shows the same rows full size over the whole window, with an X and Esc to leave.
The strip along the bottom is two columns wide; anything past a few lines is read three words at a
time down there.

**A round** is a stretch of writes by one hand. It ends when somebody says so, when the writing
hand changes, when the workbook is saved, or after five minutes' silence. The hand-change rule is
the one that matters: agent, then you by hand, then agent again is three rounds, so your own edit
sits between two of an agent's rather than folded into either.

```js
await api.writeModule("Ledger", text, project, { by: "claude" });   // who wrote it
await api.changes({ action: "snapshot", label: "taught Ledger about dates" });
await api.changes();                                                 // the rounds
await api.changes({ action: "diff", round: 4, module: "Ledger" });    // what that one did
```

Label a round on the way OUT, not on the way in: an agent describes what it did far better than
what it was about to do, and one that forgets to open a round still leaves a usable one. A
snapshot costs nothing - a round is a divider, not a copy - so call it whenever the work has
shape.

**What it costs** is one copy of a module's text the first time a round touches it, which is the
text the write path had already read to diff against, and nothing at all for modules nobody
edited. Texts are stored by content hash, so a module written five times in a round costs one
before and one after, and an after that becomes the next round's before is stored once between
them. The counts are worked out when somebody LOOKS, never on the write path.

**It writes nothing anywhere.** The log lives in the session and goes when the session does. It
began as a file under the product's own data directory and that was wrong: nothing in production
may depend on an external log file, and a pane that only works while a file it wrote is still on
disk has a second way to be wrong. The span it covers is the one it is for - reviewing what an
agent is doing while it does it.

Past 64 MB of held text per project the oldest rounds let their texts go and say so, which the
pane draws as "text let go" rather than as an empty comparison. The rounds themselves stay: they
are the record, and they cost almost nothing.

**What it does not cover** is everything that is not module code: references, project properties
and form designs. The `covers` field says so, for anything reading the log rather than looking at
it - an agent deciding whether the absence of a row means a module was untouched or merely
unwatched. The pane does not draw it: a caveat under every view is noise to somebody who has read
it once.

`change-log.mjs` pins it against a fixture of its own (`tools\New-ChangeFixture.ps1`), whose
`Untouched` module is edited by nobody, which is how "the log did not over-report" is a real
question:

```bash
node tools\harness\change-log.mjs
```

### Source control

A git repository behind the folder a project's modules are exported to, and a pane that works
it. The rows are the project's modules LIVE against the branch head; a commit is save, then
export, then `git commit --only` of the ticked rows' files; history opens to the modules each
commit touched, each to its comparison against the live text, with Open this version and
Restore. [source-control.md](source-control.md) is the design; this is how to drive it.

```js
await api.scm({ action: "settings", folder: "C:\\src\\book" });  // remember the folder per project
await api.scm({ action: "init" });                    // git init there, on main: autocrlf off, .gitignore
await api.scm({ action: "identity", name: "Ada", email: "ada@example.com" });
await api.scm({ action: "remote", url: "https://github.com/ada/book.git" });  // origin; the
                                                      //    first push sets the upstream
(await api.scm()).rows;                               // -> [{module, kind, file, status, from}]
await api.scm({ action: "commit", message: "the fixture as built" });   // every changed row
await api.scm({ action: "commit", message: "just Ledger", modules: ["Ledger"] });
                                                      // -> {hash, short, committed, skipped,
                                                      //    status}
await api.scm({ action: "log" });                     // -> {commits: [{hash, short, author, when,
                                                      //    subject, body, files}]}
await api.scm({ action: "diff", module: "Ledger" });  // live against HEAD, sync diff rows
await api.scm({ action: "show", module: "Ledger", ref: "abc1234" });  // the text then, rows vs live
await api.scm({ action: "open", module: "Ledger", ref: "abc1234" });  // the read-only tab
await api.scm({ action: "restore", module: "Ledger", ref: "abc1234", by: "claude" }); // {did, why}
await api.scm({ action: "blame", module: "Ledger" }); // -> {lines: [{line, hash, short, author,
                                                      //    when, summary}], uncommitted: [lines]}
await api.scm({ action: "checkout", ref: "feature" });  // refused while the workbook is dirty
await api.scm({ action: "checkout", ref: "origin/feature" });  // a remote's branch: a local one
                                                      //    of that name, tracking it
await api.scm({ action: "branch", name: "feature/dates" });  // a new branch, cut from the head
await api.scm({ action: "undo" });                    // the head back one commit -> {hash, short,
                                                      //    subject, message, status}; refused
                                                      //    with the status's undoBlocked words
await api.scm({ action: "import", modules: ["Account"] });  // a Folder row into the project
```

**The three copies stay in order**: the editor's text is never behind the workbook, and the
workbook is never behind the repository. A save made through this editor writes the folder in
true-up mode, so a developer with VS Code on the same folder sees a normal working tree; a save
made from Excel's own window is not seen, and the folder catches up at the next save here or at
Commit. Computing the rows writes nothing.

**The rows compare code.** A file's attribute header and a form's design are compared at commit
time by the export, not on every refresh, so an attribute-only change shows as clean in the pane
until the next save or commit writes it. The reply's `covers` field says so.

**The Folder section is the outside-change signal**: a checkout, a pull, an edit in another
editor. The host watches the folder and the repository's HEAD and refs and taps the pane with a
stamp; the pane re-reads a moment later if it is showing. Nothing imports silently: `import`
does, through the sync import, which keeps tabs and the caret and applies annotations after.

**Restore lands as a change-log round** labelled with the commit, through the ordinary module
write, so the Changes pane can take it back. A form's restore is its code only, and `did` says
so.

**Blame runs on the committed file**, never the working copy, and maps its lines onto the
editor's through the same diff that draws the rows: an equal pair carries the commit to a live
line, every other live line is `uncommitted`. The page paints it as end-of-line text on the
model and refetches when the model's version moves.

**Remotes fail in words.** Fetch, pull and push run with `GIT_TERMINAL_PROMPT=0` under a 120s
deadline, so a missing credential helper answers rather than hangs; Git for Windows' own
credential manager is the login story, and xlide never sees a credential. A pull that conflicts
leaves the folder `conflicted`, blocks Import, and offers `abort`.

**What it costs**: a status reads every module's text on the host thread, then runs git a few
times over the folder's path on the pool thread - the working tree, the head's files, the
branches, the identity, the last commit. Every invocation is logged with its arguments, exit
code and elapsed time, so a slow refresh names the command that was slow.

`scm.mjs` pins it against a fixture of its own (`tools\New-ScmFixture.ps1`), initialising a
repository in a temporary folder, committing, branching, blaming, restoring, importing, and
putting the fixture back. Where the pane holds the most at once - rows, a picked row with its
comparison, an opened commit - it also reads the pane for contrast in both themes. It needs
git.exe and fails naming it rather than skipping:

```bash
node tools\harness\scm.mjs
```

### Waiting, rather than sleeping

```js
await api.until("window.xlideBridge.documents.all().length > 1");
await api.waitForLog("rename:");
await api.assert("surfaceReady");
await api.waitUntilResponsive();

// And on the CLIENT side, for anything the door cannot answer in one call. Not `api.until`,
// which asks a question IN the page; this polls from out here.
import { waitFor, wait } from "./xlide-api.mjs";
await waitFor("the module to hold what was written", async () =>
  ((await api.readModule(name, project)).text ?? "").includes("End Function"));
```

**Every fixed sleep in a probe is a race that has not lost yet.** A `settle(2500)` was right until
a host round trip joined the path it was waiting on, and then it reported a working feature
broken - twice in one afternoon (2026-08-07).

**So is every read of the screen in the same breath as the call that changes it.** The editor
draws on its own schedule: a decoration removed is gone from the model when the call returns and
from the DOM at the next frame, about twenty milliseconds later. `scm-ready-page-probe.mjs`
turned blame off and counted the hint spans at once, expecting none. Until the lenses (#169) the
hints had not been drawn again after the tab switch just before it, so it counted none before and
none after and passed without ever seeing one. From the lenses on they were drawn by then, and it
failed on a product that was right. Measured 2026-11-28 in the probe's own flow: no hints on
screen before the call at the commit before the lenses and four at the lenses commit; and four
spans one millisecond after the call, none at twenty-two. Read the layer's own state for what the
call did, wait for the screen with `until`, and make sure the thing was on screen before
asserting that it left.

It is also where the live gate's time goes. Counted 2026-08-10: **130 fixed sleeps totalling about
149 seconds**, roughly 127s of it in the suites `-Live` runs, before a single Excel restart. Seven
suites had grown their own copy of the same poller and fifteen their own `wait`, which is why both
now live on the client instead.

| suite | was | now |
| --- | --- | --- |
| `format-positions.mjs` | 29.9s | **6.0s** |
| `three-copies.mjs` | 29.2s | **2.8s** |
| `settings-bite.mjs` | 25.8s | **0.9s** |
| `module-sync.mjs xlide` | 16.0s | **2.1s** |
| `module-sync.mjs builtIn` | 15.9s | **2.1s** |
| `analysis-freshness.mjs` | 15.5s | **7.1s** |
| `import-guard.mjs` | 9.3s | **3.8s** |
| `colouring.mjs` | 5.3s | **0.4s** |
| | 146.9s | **25.2s** |

Each measured against the committed version on the same live session, same check counts, and run
two or three times over to see whether taking the sleeps out had made them flaky. None of them
moved by more than 30ms between runs.

Two suites are deliberately only half converted. `import-guard` keeps three sleeps, because they
sit directly in front of assertions about the module's text and waiting on that text would be
waiting for the answer. `three-copies` keeps one, for the two steps with no reliable observable.

**Not every wait is a sleep.** Some of the biggest savings here were poll INTERVALS, not settles:
`analysis-freshness` re-checked its predicate every 1500ms, so every wait cost up to a second and
a half of pure latency after the thing had already happened. The door answers in well under a
millisecond, so 200ms is politeness enough.

**And measure before assuming.** The three Excel restarts in a `-Live` pass looked like the
obvious target and are **3.9s each**, so they are not worth touching. `immediate-watch` looked
like a target too and is only 3.7s of sleeps inside 21s; the rest is real host work.

> **"There are rows" is not "the rows are the ones you asked for."** Switching the sync dialog to
> the import direction and then waiting for `.sync-item` to be non-empty is satisfied instantly by
> the EXPORT rows still on screen, so the check read the wrong plan. It failed on the shared
> planner and passed on the built-in one purely because the two take different times to answer -
> a red that was entirely the harness. Wait for the rows to CHANGE, then to settle. This is the
> third shape the same mistake took in one afternoon: a condition that is already true.

> ### Two rules for replacing a sleep, both paid for on 2026-08-10
>
> **Wait on a DIFFERENT observable from the one under test.** The colouring suite's first rewrite
> waited for the bare call to be painted as a call, which is exactly what its first check then
> asserts - so that check could no longer fail, only turn into a timeout. It waits on the
> declaration site now, which no check reads. A readiness wait that names the assertion has
> laundered the assertion into the setup.
>
> **The sleep may be hiding a vacuous pass, so removing it needs more care than deleting it.**
> `three-copies` polls for the three copies to agree, with the sleep in front. Take the sleep out
> and the poll runs before the operation has reached any copy, finds them agreeing on the text from
> BEFORE, and passes having measured nothing. Each step waits for the change to land in ONE copy
> now, and `agree` still decides about all three.
>
> **And some steps have no reliable observable.** Format Module is idempotent, so a wait for "the
> text changed" times out on a healthy product; undo does not reliably take the typed line back
> out either. Both were found by writing the wait and watching it fail. Those two keep a bounded
> settle, named as such - which also exposed something the suite never established: it only ever
> asked whether the three copies AGREE, so an undo that did nothing at all passed it.
>
> **Settling is not the same as having happened.** `waitUntilStable(findingSpot)` after Format
> Module returns immediately, because for the first few hundred milliseconds the finding sits
> perfectly still at its OLD position - the analyser has not run again yet. Three quiet polls is
> satisfied by a thing that has not started. Wait for it to MOVE, then for it to settle.

> ### An ad-hoc script with no `finally` cost three runs and a wrong conclusion
>
> Chasing what `undo` does, a throwaway `node -e` wrote the suite's seed into `HelpersExtra` and
> then died on an unrelated bad predicate, with nothing to put the module back. Every run after
> that captured the SEED as its `original` and dutifully restored it, so the damage cemented
> itself, and `format-positions` began failing its retirement check against a module whose
> `Thing` no longer existed. That was read as a pre-existing product failure for three runs.
>
> `testing.md` already says a probe that mutates the fixture must put it back in a `finally`. The
> rule applies to the throwaway one-liner too, and that is the one it is easy to exempt. Nothing
> reached disk - `artifacts\fixtures\RenameFixture.xlsm` was never written - so a restart would
> have fixed it, which is worth remembering before repairing a fixture by hand.

### Not being stuck behind a modal

```js
await api.guard(true);           // for the length of an unattended run
…
const g = await api.guard();     // g.cleared says what it took off the screen
await api.guard(false, { forget: true });
```

- `dialogs()` needs **no host thread**, so it answers while everything else would time out. It
  returns each dialog's caption, **the text it says**, and its buttons.
- A **notice** (every button an acknowledgement) is safe to clear; a **question** is only ever
  declined, guard or no guard.
- With the guard **off**, a dialog the door did not raise is left alone however long it stands -
  right for a person at a keyboard, wrong for an unattended run.

> **`heartbeatAgeMs` cannot detect a modal.** A VBA modal PUMPS messages, so the host thread keeps
> completing poll ticks the whole time it is blocked: measured at under 140ms through fourteen
> seconds of being stuck. What is standing is the only evidence that something is standing.

---

## 3b. Import and export, and why the api and the button cannot disagree

A project's modules go out to a folder as `.bas` and `.cls` files and come back from one. The same
files the companion editor writes and reads, so a repository can be worked on from either end.

The rule this surface is built to is the one that matters most about it: **an api action must leave
the same state the equivalent UI action would.** It is not upheld by care here, it is upheld by
construction. The dialog and the `sync` route reach the same call in the host, `HandleSync`, and
neither of them knows how to write a file by itself. There is no second implementation to drift.

```js
import { open } from "./tools/harness/xlide-api.mjs";
const api = await open();

// What an export WOULD do. Nothing is written.
const plan = await api.syncPlan("export", { folder: "C:\\src\\modules" });
for (const item of plan.items) {
  console.log(item.status, item.file, item.detail);
}
// will-create  Helper.bas    Create
// unchanged    Runner.bas    Already the same

// Do it. Without `ids`, `select` decides: "checked" takes the rows the plan itself ticked.
const wrote = await api.syncApply("export", { folder: "C:\\src\\modules" });
console.log(wrote.summary);   // 5 changed, 0 skipped, 0 removed, 0 failed

// And back the other way, after editing a file on disk.
const back = await api.syncPlan("import", { folder: "C:\\src\\modules" });
await api.syncApply("import", {
  folder: "C:\\src\\modules",
  ids: back.items.filter((i) => i.status === "will-update").map((i) => i.id),
});

// The folder is remembered per project, so later calls can leave it out entirely.
await api.syncPlan("import");
```

Each row carries a side-by-side comparison in `diff`, and the same one with the VBA attribute
headers left in as `diffWithHeaders`.

**Both are condensed, and capped.** A run of identical lines longer than three either side of a
change becomes one line of kind `gap`, whose `left` says how many were left out; and a comparison
longer than 400 lines stops with a gap saying how many were not shown. Nothing about the DECISION
passes through that - statuses are settled over the whole comparison - it is only what is drawn.

It matters more than it sounds. A first export compares every module against a file that is not
there, so every line is a change and there is nothing to condense: for a project of 81,795 lines
the plan was 15.1MB of which 100% was comparison lines, for a dialog that shows one row at a time.
Capped, the same plan is 0.31MB. The dialog draws the first and offers the second behind a
tick box, because nobody edits a header but it is exactly what decides whether an exported file
comes back as the same kind of module.

**A row with nothing to show does not draw itself at all.** Both planners stopped comparing a
row whose two sides are known to agree, a pipe apart and for the same reason: the status comes
from a string equality, never from the comparison, so the screenful of agreement was only ever
going to condense back to one line. The built-in planner skips the comparison; the engine stops
sending it and the shim writes the surviving line from the row's own text, using the same
method, so an unchanged row is the same object whichever planner answered.

Measured on the same project of 81,795 lines, and the second plan is the one a developer
actually waits for, because the first thing anybody does is export:

| | built in | shared |
| --- | --- | --- |
| a first export, every row a new file | 241ms | 1,724ms |
| planning again, every row unchanged | 249ms | **689ms**, was about 1,700ms |

The 163,000 comparison entries were 1,417ms of a 1,710ms plan, in the pipe and the two JSON
passes either side of it. What is left of the shared planner's 440ms is the module sources
going out and `leftRawCode` coming back, and that stays: it is what an apply writes, and it has
to be their bytes for the two products to write the same file.

A first export is unchanged at 1.7s, on purpose. Those rows have real differences to draw and
their planner is the one that draws them.

### What the statuses mean

| status | export | import |
| --- | --- | --- |
| `will-create` | the folder has no such file | the project has no such module |
| `will-write` | the file is there and differs | not applicable |
| `will-update` | not applicable | the module is there and differs |
| `will-remove` | a file naming no live module, and only with `mode=trueUp` | a module with no file, and only with `mode=trueUpStandardClass` |
| `unchanged` | both sides already agree | both sides already agree |
| `skipping-import` | not applicable | a worksheet the project does not have, or a form whose binary sidecar is not beside it |
| `read-error` | not applicable | the file would not read |

### Which planner decided it

Two planners answer this, and the plan says which one did:

```js
const plan = await api.syncPlan("export", { folder });
plan.planner;   // "xlide" or "builtIn"
```

**`xlide`, the default.** The companion editor's own `moduleSyncPlan.ts`, imported out of the
xlide_vscode checkout the same way the analyzer is and running inside the engine. The two products
then decide identically about file names, module kinds, staleness and what counts as a change,
because it is one implementation. Defects in it are fixed upstream and both products get the fix.

**`builtIn`.** The same decisions worked out in the add-in, in `Xlide.Vbe.Core.Sync`. It needs no
engine, so import and export keep working when the engine is down.

Switch it with the setting, from the api or from the Settings dialog:

```js
await api.settings({ syncEngine: "builtIn" });
(await api.settings()).syncEngine;

// THE OTHER PATH, and it is not the same one. This is what a control in the Settings dialog does:
// the page posts the one field that changed, and the host lays it over what it holds.
await api.act("settings", { key: "formatIndentSize", value: 3 });
```

**Test settings through BOTH paths.** They are genuinely different code, and the page's has lost
a field twice. Until 2026-08-11 it sent values it assembled itself and `syncEngine` was missing
from them; the host read the absence as the shipped default, so changing the indent size from the
dialog quietly reset the developer's chosen planner. Until 2026-12-04 it sent the whole object
built from the last echo, so the second of two changes made inside one round trip took the first
back. The page now posts one field per change (`bridge.changeSetting`). Every settings test at
the time of the first went through the route, where neither defect can occur.

**The fallback is silent, and this is why the plan reports its planner.** If the shared planner
cannot be reached the built-in one answers and the request succeeds, because a developer pressing Export
while the engine is starting should get their export, not a lecture. It is written to the log every
time. Do not write a test that asks for one planner without asserting `plan.planner`: this suite
did, and passed 31 checks against the built-in planner while asking for the shared one, because the
modules could not be serialised to the engine and nothing said so.

### Some things worth knowing before driving it

**A document module cannot be created from a file.** A sheet belongs to its workbook. That row
comes back `skipping-import` with a warning rather than failing at apply time; when the module
already exists, its code is replaced normally.

**A FORM CAN, since 2026-08-16, and it arrives whole.** This was the last refusal standing between
the product and a form that round-trips through source control. A form exports as three files -
the header text, the binary sidecar the VBE's exporter writes beside it, and xlide's own `.form`
markup - and the first two are exactly what the VBE's IMPORTER reads, so the form comes back with
its controls, its fonts, its pictures and its code.

Three things worth knowing before driving it:

- **The pair must be whole.** The header carries `OleObjectBlob = "Name.frx"`, and that name is
  the contract between the two files. Without the sidecar the row is `skipping-import` and the
  warning NAMES the file it wanted. (The built-in planner says so before the apply; the shared
  planner has never heard of a form's sidecar, so its row fails at the apply instead, with the
  editor's own log quoted in the failure.)
- **The extension does not decide, the CONTENT does.** The shared planner writes a form's code as
  `.cls` (xlide_vscode#21) where this product writes `.frm`, and the bytes are identical either
  way, so a file beginning `VERSION 5.00` with the MSForms coclass in its first `Begin` is read as
  a form whatever it is called. The import stages a copy named `.frm` regardless, because the
  editor's importer decides what to make from the extension.
- **The `.form` row beside a create is offered UNTICKED.** The sidecar is authoritative: it
  carries the whole form, so applying the text on top can only take things away if the two
  disagree - the markup's control list is TOTAL, and a `.form` out of date with its `.frx` would
  prune controls the binary brought in. Ticking it is the developer's choice, and the apply then
  reports exactly what it added and removed.
- **A form's pair is a CREATE here, by decision.** The shared planner refuses to create a
  userform from a file because the EXTENSION'S applier cannot: it imports by writing the CLOSED
  file's container directly, and here the workbook is open in the host and the file is locked.
  This product's applier hands the pair to the VBE's own importer on the OPEN project instead,
  so the engine's stand-in re-marks that row `will-create` when the `.frx` sits beside the
  `.frm` (decision 15 in [decisions.md](decisions.md); xlide_vscode#27 asks for the shared
  mechanism that would make the override unnecessary). NOT IN ACCESS: its VBE carries no
  MSForms - Access VBA has no UserForms at all - so the promotion stands down there and the
  planner's refusal is the truth. The same rule gates every create surface: the page offers
  no "New UserForm" in Access, and `component?action=add&kind=form` refuses with the reason
  rather than relaying the COM failure the VBE would answer.
- **Export ships what is ON SCREEN.** The designer's document is the transaction log and the
  form only catches up on a save, so an export that skipped the save would ship the LAST one -
  the same bug Run had (2026-08-16), kept out by the same rule: an export applies-and-saves
  every dirty designer document first (the dialog does it page-side, the api route in a
  pool-side pre-step), and unwritten CODE edits are flushed with it. A document that refuses
  to apply stops the export and says why, exactly as it stops a run.

Renaming a form in source control means three edits to the header, not one: the `Begin` line, the
`Attribute VB_Name` line, and the `OleObjectBlob` line. Miss the first and the editor refuses the
pair with "Errors during load" (measured 2026-08-16).

**Removing is always opt-in and never touches a document.** `mode` defaults to the safe value in
both directions, and import true-up only ever deletes standard and class modules.

**Importing a class can change modules you did not select.** VBA unifies identifier case across a
project: bring in a class named `Tally` and a local variable spelled `tally` in some other module
becomes `Tally`. The next export will honestly report that module as changed. This is the editor's
doing, not this product's, and it is a good reason to look at an export plan after an import.

**An exported file is never half written.** The content goes to a `.<name>.xlide-partial` file
beside its destination and is then moved over the top, which the file system does as one step,
so nothing reading the folder can catch a truncated module: not the companion editor watching
it, not a build, not another Excel importing from the same folder. That last one is the case
this side has no lock for, and it is the reason the write is shaped this way rather than a
lock being added. A `.xlide-partial` left behind is junk from a process that died mid-write; it
is never read as a module, because it is neither a `.bas` nor a `.cls`.

**`action=browse` blocks.** It raises the system's folder chooser, which is what the dialog's
Browse button uses, and it does not answer until somebody closes it. A harness sets the folder with
`syncSettings({ folder })` instead.

## 3a. Language, and what the host will not store

Two tests, because there are two different exposures and only one of them is ours.

```bash
node engine\test\language.mjs                    # headless, a gate step, 18 scripts
node tools\harness\language-live-probe.mjs       # live, needs a running host; a -Deep gate step
```

**The engine matrix is about OFFSETS.** The companion product decodes the workbook's VBA streams
itself, so its language risk is code pages; this product never touches those bytes, and its risk
is arithmetic. Every language feature names a position as a number of units into the source, and
a byte count or a code-point count anywhere in the chain drifts by the width of the non-ASCII
text to its left. That is invisible in an English module, gets worse further down the file, and
corrupts an edit rather than failing one. The matrix drives 18 scripts plus astral emoji through
open, diagnose, outline, definition (checking line **and column**) and rename (comparing the
whole produced text). All pass.

**The live probe is about what survives the round trip**, and the headline is not ours:

> **VBA stores module text in the system ANSI code page, not in Unicode.** A character outside
> that page does not survive being written at all - it comes back as a question mark, from Excel,
> before xlide sees it. On a Western European system, measured 2026-08-07: accented Latin
> survives, and Cyrillic, Greek, Hebrew, Arabic, Thai, CJK and emoji do not.
>
> This is why the companion product patches `PROJECTCODEPAGE` in its own tests - the code page is
> a property of the VBA project. Nothing in xlide_vbide can widen it.

The probe reports which scripts survive on the machine it runs on rather than asserting a list,
and fails only when text reaches COM and is then lost by **our** code.

### The other thing the host will not store: a tab

> **VBA's code store cannot hold a tab character.** The editor expands every one it is handed to
> the next four-column stop. Measured 2026-08-07 on both write paths this product uses
> (`AddFromString` for a whole module, `DeleteLines` + `InsertLines` for a small change) and for
> tabs that are not leading whitespace either: `"    Dim n\tAs Long"` comes back as
> `"    Dim n   As Long"`.

So there is **no "indent with tabs" setting**, and there cannot be a working one. While there
was, the page indented with tabs and the workbook held spaces, and the two disagreed for as long
as the module stayed open, which is the one thing a surface covering the host's own editor must
never do. It was removed on the developer's call the day it was measured. A `format.useTabs` in
an older settings file is ignored rather than read.

What remains is **Indent size**, in spaces, governing typing, smart Enter, Backspace and Format
Module alike. Backspace is what makes that bearable: with `useTabStops` on, pressing it in a
line's **leading whitespace** takes back a whole indent level rather than one space, and
everywhere else it deletes one character as it always has.

```bash
node tools\harness\format-positions.mjs   # positions, parity, and the Backspace behaviour
```

`act("backspace", {times})` drives it. The `type` route cannot: it goes through
`trigger("keyboard", "type")`, which only ever inserts.

### Pressing a key, which is not the same as typing one

```js
await api.act("press", { key: "Enter" });     // Enter, Tab, Backspace, Delete, Escape
await api.act("press", { key: "Tab", times: 2 });
```

**Monaco applies its enter rules to a newline typed as ONE character, and not to one that
arrives inside a longer string.** So `type("...\r\n")` inserts a line break without running
any of the behaviour a developer's Enter runs: auto-indent, smart Enter's block layout, the
closer it writes, comment continuation, comment-spacing mirroring. Every one of those was
live-untested until `press` existed on 2026-08-09, and a fix to the indentation rules the same
day had to ship reasoned rather than measured for want of it.

**`press` and `key` are different tools and the names are not decorative.** `press` types into
the page's editor. `key` dispatches a synthetic `KeyboardEvent` at the document, for the chords
this product binds there itself, Ctrl+W above all. Monaco does not act on synthesised events,
so `key` cannot type and `press` cannot test a chord.

And one thing to expect when asserting on what Enter produced: **the editor unifies identifier
case across a project**, so a loop variable typed `item` comes back `Item`, in the opener as
well as in the generated `Next`. Compare case-insensitively or the assertion fails on correct
behaviour.

### The form designer, driven

The designer route is [userform-designer.md](userform-designer.md)'s M1 landing: a UserForm's
whole design as data, and the mutations that build one, all through the MSForms designer
object model with project trust OFF. Day to day it drives like everything else here:

```bash
node tools\harness\xlide-api.mjs designer EntryForm
node tools\harness\xlide-api.mjs designer EntryForm markup
node tools\harness\xlide-api.mjs designer EntryForm add commandButton OkButton left 126 top 200
node tools\harness\xlide-api.mjs designer EntryForm set name OkButton property Caption value Start as text
node tools\harness\xlide-api.mjs designer EntryForm remove name OkButton
```

`markup` prints the form in the markup layer's language - the text the markup tab will hold -
and `applyMarkup(module, text, project)` on the client applies an edited document back as a
name-keyed diff: add a control by adding a line, remove one by deleting its line, and nothing
the text does not speak of is touched. A document that does not parse applies nothing, with
the line named.

The designer TAB - the product's own surface over that route - drives through `act`, and its
gestures are the ones a hand makes. The tab must be open first (`pane open face design`):

```bash
node tools\harness\xlide-api.mjs pane open EntryForm face design
node tools\harness\xlide-api.mjs act designerSelect module EntryForm control RegionPick
node tools\harness\xlide-api.mjs act designerDrag module EntryForm control RegionPick dx 24 dy 12
node tools\harness\xlide-api.mjs act designerResize module EntryForm control RegionPick edge se dx 24 dy 12
node tools\harness\xlide-api.mjs act designerResize module EntryForm edge se dx 20 dy 12
node tools\harness\xlide-api.mjs act designerToolbox module EntryForm kind CommandButton left 230 top 120
node tools\harness\xlide-api.mjs act designerDelete module EntryForm control RegionPick
node tools\harness\xlide-api.mjs act designerOpenTab module EntryForm container Wizard tab Page2
node tools\harness\xlide-api.mjs act designerTabMenu module EntryForm container Wizard
node tools\harness\xlide-api.mjs act designerCanvas module EntryForm
node tools\harness\xlide-api.mjs command save
```

`designerSelect` picks on the canvas and `designerCaret` picks in the markup, and the two are
one selection: selecting a control washes its whole BLOCK in the document (its header, its
properties, a container's children), and putting the caret inside a block selects that block's
control on the canvas. `designerCanvas` answers `markupBlock` as `{from, to}` for the read side -
count that rather than `.designer-block-mark` elements, which monaco draws a frame later and only
for the lines in view. A press on the canvas but OFF the form selects the form.

`designerDrag` sends the REAL pointer sequence at the control - the press goes to whatever the
hit test answers, which is how an invisible overlay over the canvas gets caught - and its
deltas are POINTS, the document's own unit. **A drag that ends over another container REPARENTS**:
the control is carried into whatever container the pointer is over as the gesture runs, and the
drop moves its whole block under that container with its position in the new container's
coordinates. What decides is where the pointer ENDS, not how far it went, so aim a short drag from
a control near a container's edge rather than a long one from the middle - and remember the path
has to be on screen, because a drag whose end point is outside the canvas box hits nothing and the
control clamps at its parent's edge instead (a 640x409 window leaves the canvas about 48px tall,
which is enough to move a control and not enough to move it anywhere else). `designerResize` does the same through a named
handle (`edge` is `nw`, `n`, `ne`, `e`, `se`, `s`, `sw` or `w`), and with no `control` it pulls
the FORM's own frame. Both scroll their target into view before aiming, because a hand does: on
a narrow window the form is wider than the box that holds it, and a control clipped out of the
canvas still reports a rect, so a hit test aimed there answers whatever paints at those
coordinates instead. Either way the drop rewrites that line's geometry in the document rather
than writing the form: `designerCanvas` then reports `draft: true`, `dirty: true` and the new
box, `designerMarkup` shows the rewritten line, and the form itself does not move until
`command save`, which is the tab's Ctrl+S. One undo takes a whole gesture back, and
`designerCanvas`'s `undoable` says whether the document still has one to give.

**A GROUP is gathered and driven the same way a hand does it:**

```bash
node tools\harness\xlide-api.mjs act designerSelect module EntryForm control NameBox
node tools\harness\xlide-api.mjs act designerSelect module EntryForm control Taxable extend 1
node tools\harness\xlide-api.mjs act designerMarquee module EntryForm left 4 top 4 right 210 bottom 60
node tools\harness\xlide-api.mjs act designerArrange module EntryForm how left
```

`extend` is Ctrl+click - it adds a control to the selection or takes it back out, leaving the
ANCHOR where it is - and `designerMarquee` drags a rubber band over the form's own ground between
two corners in POINTS, selecting every control of that ground it TOUCHES. `designerCanvas` answers
the whole selection in `group`, anchor first, while `selected` stays the anchor's own name.

`designerArrange` is the native Format menu's arrange group, which lives on this canvas's context
menu because the product has no menu bar: `how` is `left`, `centreX`, `right`, `top`, `centreY`,
`bottom`, `width`, `height`, `across` or `down`. The anchor is the reference and never moves; a
drag, a nudge and a Delete all carry the whole group, and each is one edit and one undo step.

**DEPTH and TAB ORDER are the two M6 gestures, and each has its own kind of proof:**

```bash
node tools\harness\xlide-api.mjs act designerZOrder module EntryForm control OkButton front 1
node tools\harness\xlide-api.mjs act designerTabOrder module EntryForm open 1
node tools\harness\xlide-api.mjs act designerTabOrder module EntryForm control OkButton move up
node tools\harness\xlide-api.mjs act designerTabOrder module EntryForm close 1
```

`designerZOrder` writes the MODEL, not the document - the one canvas gesture that does. MSForms'
Controls collection is not in z-order and does not move when ZOrder is called, so `designer` and
`designerMarkup` cannot show the result and neither can the canvas: **the only instrument that
sees this feature is a photograph of the running form.** The suite takes one, counting red against
blue pixels of two overlapping labels.

`designerTabOrder` drives the dialog: `open=1` for the container the selection sits in, `control`
plus `move=up|down` for one place, `close=1` to press Close, and bare to read the list back. The
write is one TabIndex through the host's own setter and MSForms renumbers the rest, so read the
outcome off `designer` rather than off the list. A control with no tab stop of its own - an Image,
whose `tabIndex` is null - is not in the list, and neither is a Page.

`designerZoom` sets how large the canvas draws: `to` is a percentage or `fit`, and with neither it
answers what is showing. A percentage is clamped to 25 at the bottom and 400 at the top, and Fit
never goes past 200 - so `to=10` answers 25 and `to=500` answers 400, both `did: true`, because a
clamp is not a refusal. Everything a gesture does stays in POINTS whatever the zoom - twelve
points at 200% is twelve points in the document - because only the screen boundary knows about the
scale. Fit measures the canvas as it stands, so it answers a different number in a different tab.

**AN EDIT FROM OUTSIDE THE FUNNEL** is the one thing this surface asks about rather than hears.
Every designer mutation xlide makes re-projects the open tab; an edit made in the native designer
underneath - or by a sync import, which applies markup straight at the form - goes round all of
it, and nothing in the object model announces one.

```bash
node tools\harness\xlide-api.mjs designer EntryForm liveness
```

It answers which open designer tabs it re-projected, or that they all already showed their forms.
In the product it runs on the window events that already fire - a window appearing or going, never
one moving, with a half-second floor between checks - because a native designer session is
bracketed by exactly those. The key is each control's name and bounds and nothing else: **49
wrappers and 3ms**, against a full projection's 120 and 6ms. So it catches add, remove, rename,
move and resize, and deliberately not a property changed without one of those.

Driving it needs an outside edit, and the api's own routes are all inside the funnel. Use a sync
import of a `.form`: it applies through the markup diff without touching the tab, which is exactly
the shape of a native edit. That is what the suite does.

**WHAT THE SAVED WORKBOOK SAYS WAS CHANGED**, per control, read out of band from the file on disk:

```bash
node tools\harness\xlide-api.mjs designer EntryForm baseline
```

The `.xlsm` is a ZIP, `xl/vbaProject.bin` inside it is a compound file, and MSForms writes a
PropMask naming every property that is not the file format default. No export, nothing written,
and no COM crossing into the design - which is what makes it safe to ask on a developer's own
workbook. `saved` is false when there is nothing on disk yet, and the projection then compares
against a bare coclass exactly as it did before.

READ IT KNOWING WHAT A SET BIT MEANS. The mask measures against the FILE FORMAT default, not
against what the developer chose. Every control on a Tahoma form lists `FontName`, because the
file's default is MS Sans Serif; every CheckBox, OptionButton and ToggleButton lists `BackColor`
and `ForeColor` whatever was done to them. It is the short list of properties worth ASKING about,
not the answer.

The same walk lives twice on purpose - here, and in `tools\harness\saved-design.mjs`, which reads
a workbook with no editor running at all:

```bash
node tools\harness\saved-design.mjs artifacts\fixtures\FormFixture.xlsm
```

Both were written against [MS-OFORMS] rather than against each other, so pointing them at one
workbook and diffing is the check that catches a misreading their author would otherwise make
identically in both. On the fixture they agree on all nineteen controls.

**PICTURES load from a file and draw on the canvas** since 2026-08-16. There is no picture verb,
deliberately: a picture is a property, so it goes through the property writes that already exist -
the api's `set`, and the panel's `editProperty` for whichever control the panel is showing.

```bash
node tools\harness\xlide-api.mjs designer EntryForm set name Badge property Picture value F:\GitHub\xlide\xlide_vbide\assets\images\extension_logo.png
node tools\harness\xlide-api.mjs designer EntryForm set name Badge property PictureSizeMode value 3
node tools\harness\xlide-api.mjs designer EntryForm
node tools\harness\xlide-api.mjs act designerCanvas module EntryForm
node tools\harness\xlide-api.mjs designer EntryForm set name Badge property Picture value ""
```

The value is an absolute PATH and an empty one clears the picture, which is `Set x.Picture =
Nothing`. Two loaders in order, because one is not enough: OLE's own reads BMP, GIF, JPEG, ICO,
CUR, WMF and EMF and keeps an icon an icon, and GDI+ catches what it refuses - PNG above all,
which OLE has never read (measured 2026-08-16, `0x80004005` from the obvious call). A picture
GDI+ decodes is flattened to a bitmap, so an alpha channel becomes a colour, and the colour it
becomes is the control's own BackColor - the one that makes it disappear.

Reading is two answers for two questions. `designer` DESCRIBES the picture - `kind`, the size in
pixels, and the placement - and never carries it, because a bitmap in base64 is megabytes and that
route is read in loops. `designerCanvas` answers `pictures`: what the canvas is actually drawing,
by control, with the data URI's size and where it was placed. The PIXELS are proved the way
z-order's are, against a photograph of the running form.

**The panel's picture row is the UI half**, and it has no text box: MSForms keeps the pixels and
forgets the file, so there is no path to show. It says what it holds in the native designer's own
words - `(None)`, `(Bitmap)`, `(Icon)`, `(Metafile)` - shows a thumbnail, and offers Browse and
Clear. Browse raises the machine's own file dialog HOST-side, because a page cannot produce a
path; that is the one designated difference between the two roads, and they meet again at the
write. `ui.properties` reports the row as `picture: true` with `previewBytes` for the thumbnail.

**And a row nobody can set is no longer shown at all** (the owner, 2026-08-16), which on a
UserForm's panel removes `CanPaste`, `CanUndo`, `CanRedo`, `InsideWidth` and `InsideHeight`.

**A TabStrip's TABS are lines of the document** since 2026-08-16, indented under the strip exactly
as a MultiPage's pages are:

```text
    TabStrip Views at 212,188 size 122x56
        Tab Tab1 "Tab1"
        Tab Tab2 "Tab2"
```

So `designerTabMenu` on a strip answers `New Tab | Delete Tab` where a MultiPage's answers
`New Page | Delete Page`, and both write the document as one undoable edit that reaches the form
at Ctrl+S - through MSForms' own `Tabs.Add` and `Tabs.Remove`. The parser states the containment
both ways: a TabStrip holds Tabs and nothing else (a control over its face belongs to the FORM),
and a Tab sits under a TabStrip and holds nothing. `Page` and `Tab` have vocabularies of their own
now too, described from a live one on the open form because neither has a coclass to measure bare -
so completions under either line offer real properties rather than nothing.

The document half has a LANGUAGE SERVICE, and it is drivable at a spot rather than by opening a
widget and scraping it:

```bash
node tools\harness\xlide-api.mjs vocabulary EntryForm
node tools\harness\xlide-api.mjs act designerComplete module EntryForm line 12 column 9
node tools\harness\xlide-api.mjs act designerHover module EntryForm line 12 column 6
node tools\harness\xlide-api.mjs act designerHint module EntryForm line 12 column 40
```

`vocabulary` is what the three of them answer from: every kind, every property, measured from a
bare instance of each coclass and its own type library, sent to the page once per session. So the
useful assertion is a COMPARISON - what `designerComplete` offers against what `vocabulary`
measured - rather than a list of property names written into a suite, which is the same list
written down twice. The three acts call the real providers with the arguments monaco passes, and
each puts the caret at the spot first, because a developer raising the widget has been there.

What each answers: completions give the control kinds where a line can open one (scaffolded whole,
with the drop size MSForms uses), the owning kind's property names where a line can set one, the
`at` and `size` clauses once the name is behind the caret, and a property's enum members on the
value's side of the `=`. Hover answers a kind's coclass, a control's placement in points, or a
property's type, default, members and the library's own sentence. The hint is the header's grammar
with the clause the hand is on. All three follow the CONTAINER: under a MultiPage the only kind
offered is `Page`, and a non-container's indented lines offer properties alone.

`designerOpenTab` opens a tab of a MultiPage or a TabStrip, `tab` being a page's name, the tab's
label, or a 1-based position. A MultiPage draws that page's controls and selects the PAGE, which
is the native designer's own gesture, so the Properties panel follows to the page and the markup
caret lands on its line - and a drop then lands on the page you are looking at. A TabStrip only
marks the tab: its tabs are an index rather than containers, and the runtime draws the same
controls under every one of them. The read side is `designerCanvas`'s `containers`, one row per
tabbed container with its `tabs`, the `open` index and the `page` that index names.

**Which page is open is VIEW state, and that is a designated deviation**: the native designer
writes the container's `Value` and dirties the form, and this canvas does not, because reaching
page two must not rewrite the developer's form - `designerCanvas` reports `dirty: false` right
after an open. A form that should OPEN on a given page says so through the Properties panel, where
every other unprinted property is said.

`designerTabMenu` right-clicks a MultiPage's tab strip and answers its items as a ` | ` separated
list - `New Page | Delete Page`, the native designer's own pair - with a disabled item marked
`(disabled)`, which is what Delete Page is for a MultiPage that has no pages. Pick one with
`chooseMenuItem`. `tab` names a tab to right-click (which opens that page first, so the item acts
on the page named) and is omitted for the strip itself, where Delete Page still acts on the page
that is open. A TabStrip opens NO menu and the act answers `did: false`: its tabs are not in the
markup dialect, so there is no line to add or take away and every item would be a claim the
product cannot keep.

**Read what both acts answer.** An open menu closes when the tab under it changes, so a driver
that fires `designerTabMenu` and `chooseMenuItem` without looking at either reply has no way to
tell "the item ran" from "there was no menu by then": `designer-features.mjs` did exactly that
and a lost menu surfaced twenty seconds later as a timeout waiting for an edit nobody had asked
for. `designerTabMenu` answers the items it found, `chooseMenuItem` answers `no context menu is
open` when there is none, and either is worth one line of checking.

`designerDelete` is the same shape with the Delete key: the control's line leaves the document
with everything indented under it, and the form keeps the control until the save. It reaches a
PAGE too - the page's line and its children go, one undoable edit, which is Delete Page's own
commit under another name.
`designerToolbox` drags a kind out of the xlide palette to a point in POINTS from the form's
client origin, and the drop lands in whatever container is under it - aim inside a Frame and the
new control is the Frame's, in the Frame's own coordinates. Its `detail` answers the name the
drop chose, which is the one thing the caller cannot know in advance. To drive the
keyboard gestures by hand - arrows nudge, Shift+arrows resize, Ctrl+Z undoes - dispatch a
`keydown` at `.designer-view[data-module="EntryForm"] .designer-canvas-scroll`. Aim it with
that attribute rather than at a bare `.designer-canvas-scroll`: a session can hold several
designer tabs, and only one view is mounted at a time.

`command run` over a designer tab APPLIES the document first, then launches the form - and
saves nothing, since 2026-08-27: the native editor never saves on Run, and the save that rode
here raised Save As over a never-saved workbook behind the modal form, where cancelling it
sometimes killed the host. What opens is what the canvas shows rather than whatever the form
last held (a refused apply launches nothing and says why at the document). Two things follow for a probe. The form it
launched can be photographed - `capture("form", "Quarter Entry")`, the only picture of a
designer's work anything can take, since MSForms draws windowless and the designer's collection
describes the stored form. And after `userform?action=close` the component answers "no designer
to read" for about 400ms: the object is gone, not empty. `debugMode` reads `design` while the
form is still standing and the running-forms list empties before the designer returns, so wait
for the designer itself.

And when the canvas and the form look different, `designer-parity.mjs` measures the difference
rather than arguing about it:

```bash
node tools\harness\designer-parity.mjs
```

It launches the fixture form from its designer tab, photographs the running window, and compares
what each kind PAINTS at its top edge - a frame's rule, a tick box's glyph, the box itself for
the rest - against the canvas's own DOM, both in points from the form's client origin. It prints
a row per control and names anything a point or more out. What it does NOT compare is the model's
rectangle, which both surfaces have always agreed about and which is exactly why a four-point
difference could sit on screen for a week.

And when a gesture feels slow, two walks time the surface rather than guessing which part of it
is at fault:

```bash
node tools\harness\designer-perf.mjs
node tools\harness\surface-perf.mjs
```

`designer-perf.mjs` walks every designer interaction five times - the read routes, opening a tab,
selection, nudge, drag, resize, the toolbox drop, delete, opening a page, the strip's menu, a
marquee, an align, bring-to-front, zoom, the liveness check, a picture load, the draft preview
after a typed edit, and Ctrl+S - reporting median and worst for each, then what a projection
costs in COM wrappers with an idle tick as the floor, what the pictures put on the wire, and the
leak ledger. `surface-perf.mjs` is the same shape for everything else: opening and closing a
module tab, switching between two, reading text, completions, hover, the tree, a search, the
Properties panel following an activate, and an idle snapshot - run it against DebugFixture.xlsm,
which has real modules with real code so the language rows measure an answer rather than a miss.

Both PRINT rather than passing or failing: what counts as slow is a judgement about a person's
patience, and a threshold nobody can defend is a number the next person raises. The designer walk
resets the document between sections and puts the form back, saved, at the end, so two runs
measure the same shape.

**Read a walk's own measurement critically.** One line of the designer's was lying for a session:
the typed-edit row timed five rounds and four of them started with the canvas already previewing
a draft, so the wait they were timing was already over - 6ms against a first round of 390. Every
round starts from a clean document now and the line reads 358ms, which is the typing debounce
being paid on purpose. A round that does not start from the same place as the others is not
measuring what its label says.

`tools\New-FormFixture.ps1` builds FormFixture.xlsm - every standard control, a Frame with
children, a MultiPage with a control on Page1, and a code-behind that COMPILES against them.
Its declaration is `tools\harness\form-plan.mjs`, shared verbatim with `designer-features.mjs`
so the fixture and the suite's expectations cannot drift. Two readings worth knowing before
staging anything: the model adds controls with EMPTY captions (the native toolbox gesture is
what writes "Label1"), and the extenders name themselves by internal interface - the route
maps `IMdcText` to TextBox and friends, and passes a name it does not know through untouched,
so a third-party control stays honestly itself.

### The README's pictures

The screenshots and the tour GIF at the top of the README are staged through this same door,
so they reshoot in about a minute when the surface changes rather than rotting as the one
artifact nobody can reproduce:

```bash
tools\New-ShowcaseFixture.ps1          # QuarterlyReport.xlsm, shaped to be LOOKED at; leaves Excel open
node tools\tour\capture-tour.mjs       # stages each scene, captures the frame, writes assets\images\tour-*.png
node tools\tour\make-tour-gif.mjs      # the stills -> assets\images\tour.gif, no ffmpeg involved
```

`capture-tour.mjs` positions the frame at an exact size first (PrintWindow captures at whatever
the window is), names code rather than coordinates (case-insensitively - the recasing trap
above applies to needles too), and verifies focus landed before every shot, because a busy
session's host echoes can yank the active editor after a navigation.

One staging lesson is not written anywhere else: **a widget that takes DOM focus cannot be
shot from a script.** The quick-fix menu grabs focus when it opens, the grab fails in a window
that does not hold OS focus - which a scripted shoot's never does - and the menu dismisses
itself within a few hundred ms of `until()` seeing it. The suggest widget and the sticky
keyboard hover take no focus and stand for as long as the capture needs. Stage those.

The diagnostics scene adds its module of deliberate findings through the api and removes it
after, never saving, so the committed workbook keeps compiling for the debugger scene.

---

## 3c. The test runner

Tests are zero-argument **public** Subs in standard modules, marked with a comment directive
immediately above the declaration - the same authoring surface as xlide_vscode, so a project's
tests move between the products unchanged:

```vba
' @xlide-test tags="smoke" owner=william timeout=5s
Public Sub InvoiceTotal_AddsTax()
    XlideAssert.AreEqual 108, Invoice.TotalOf(100, 0.08)
End Sub

' @xlide-test-skip reason="needs the ledger workbook"
' @xlide-test-xfail reason="known defect 12"
' @xlide-test expected-error=13
```

The tests call the `XlideAssert` module (`AreEqual`, `IsTrue`, `Contains`, `Throws`,
`WriteLine`, and the rest of the shared surface), which `tests?action=install` writes into the
project. Assertions are non-fatal and first-failure-wins: the test runs to its end, and the
runner reads the latched message after it returns.

The whole flow, runnable:

```bash
node tools\harness\xlide-api.mjs tests install
node tools\harness\xlide-api.mjs tests
node tools\harness\xlide-api.mjs tests run
node tools\harness\xlide-api.mjs tests run MyTests
node tools\harness\xlide-api.mjs tests run "" MyTests.InvoiceTotal_AddsTax
node tools\harness\xlide-api.mjs tests runFailed
node tools\harness\xlide-api.mjs tests runFailed MyTests
node tools\harness\xlide-api.mjs tests run "" "" TestFixture.xlsm
node tools\harness\xlide-api.mjs tests run "" "" "" smoke,fast
node tools\harness\xlide-api.mjs tests run MyTests "" "" "" failed,notRun
node tools\harness\xlide-api.mjs tests debug "" MyTests.InvoiceTotal_AddsTax
```

`run` executes in the LIVE project - no staged copy, no second host - one `Application.Run`
per test with the generated runner injected for the run and removed after, and the Tests pane
streams each result as it lands. `debug` runs one test with no trap at all: a breakpoint or an
error stops in the debugger exactly as F5 on the Sub would, and the route answers when the
debug session ends. There is no timeout enforcement in-process - a looping test is stopped the
way a looping macro is, with Ctrl+Break - and the suite that pins all of this is
`tools\harness\test-runner.mjs`.

The snapshot carries `ranAt`, when the last run finished, which is what the pane says beside
its tally. `runFailed` takes a module or a file the same way `run` does, and that is what the
pane's own Failed button sends while its scope selector holds one.

**`tags=` and `outcomes=` narrow any run verb the way the pane's filters narrow its list**, and
they compose with `module=` and `file=`. Tags mean ANY of the listed (the word `untagged`
admits tests carrying none); outcomes are the pane's five chip groups - `passed`, `failed`
(failed + error + xpass), `xfail`, `skipped` (skipped + skip-marked), `notRun` - judged against
each test's current standing in its own file. The pane's **Run Displayed** button is exactly
this: the scope's own run verb plus the two facets, so `run&tags=smoke&outcomes=failed` presses
what a smoke filter and a failed-only chip are showing. An emptied selection answers in words
naming the facets; a stray outcome word is refused as a typo. The pane's tag filter is the
`#tests-tags` button (multi-select popup with counts and an `(untagged)` row), and each row's
tag chips toggle the same facet.

**EVERY OPEN FILE.** A session holds as many VBA projects as the host has files open, and the
runner sees all of them: `tests()` answers a `files` array - each with its own support state and
test count - and every row carries the `file` it came from. Three things follow, and each is a
question a single-file session cannot ask:

- a module name is only unique inside its file, so `run&module=X` runs X in every file holding
  one, and `file=` says which copy is meant;
- `XlideAssert` is a module IN a file, so support is per file: a run refuses for a file that
  lacks it and proceeds for one that has it, and an unscoped `install` fixes every file that
  needs it - every one, not only those holding tests, because that is what the chip says out
  loud when it is speaking for All Files;
- a result is filed under (file, test), so two files' `InvoiceTests.Adds` are two tests.

**A file with NOTHING TO SAY - no tests and no `XlideAssert` - is listed anyway**, with a count of
zero. It has to be: the pane's file select is how the install chip is pointed at a file, and a
file that is not offered is one the developer cannot choose. `files` carries every file the tree
has published; the tree's name is still the gate, because a workbook being torn down is briefly
the active project.

That was not always so, and the three ways it went wrong are worth knowing (all 2026-08-21):

- listed only while it held tests, carried the support module, or was being worked in - so it
  vanished from the select the moment the developer looked elsewhere;
- nothing republished the pane when the developer moved between files, so the route answered
  correctly on every read while the pane drew a picture 36 minutes old;
- the session's one-word `support` counted only files that HOLD TESTS, which with nothing open
  holding tests is vacuously satisfied - a green chip whose tooltip said "every open file that
  holds tests carries an XlideAssert", true and about no files at all.

**The install chip answers for whatever the file select is pointing at**: one file, and it is that
file's and installs into it; All Files, and it is the worst standing among all of them and
installs into every one that needs it. `tests-support.mjs` pins it, and needs files that DISAGREE
about XlideAssert to ask the question at all:

```bash
node tools\harness	ests-support.mjs
```

`run&file=` on a file with no tests answers `no tests to run in <file>` rather than refusing to
find it, and `install&file=` puts XlideAssert in.

**The scope selector** is the panes' own state and is not told to the host, so it is driven
through the page rather than through a route. Both list panes carry one: `#problems-scope` and
`#tests-scope`, each offering All Modules, Current Module (which follows the active tab), and -
when more than one file has rows - an `<optgroup>` per file holding a whole-file scope and that
file's modules. It is rebuilt from the rows themselves, so it follows files opening and closing.
In the Tests pane the scope also retargets the run buttons: Run All becomes Run File or Run
Module, and the file rides along with the verb.

```bash
node tools\harness\pane-scope.mjs
node tools\harness\multi-file.mjs
```

`pane-scope.mjs` drives both panes' selectors in any session; `multi-file.mjs` is the pair
suite and needs both test fixtures open, with DebugFixture beside them as the file that holds
no tests at all:

```bash
tools\harness\Start-Excel.ps1 -Fresh -Workbook artifacts\fixtures\TestFixture.xlsm,artifacts\fixtures\TestTwinFixture.xlsm,artifacts\fixtures\DebugFixture.xlsm
```

`tools\New-TestFixture.ps1` builds TestFixture.xlsm for working ON the runner: an Invoice
module under test, eleven directives covering every outcome the runner can answer (a
deliberate red among the green, a skip, an xfail, expected-error both ways, Assert.Throws),
and XlideAssert already installed and saved - it opens ready to Run All.

`tools\New-TestTwinFixture.ps1` builds its companion, TestTwinFixture.xlsm, to be opened
BESIDE it. Its Invoice and InvoiceTests deliberately share the other fixture's module names
with different bodies and different failure messages, so a result filed by module name alone
lands visibly on the wrong file; its Ledger module has no counterpart, so a file scope shows
more than a module scope can.

---

## 3d. The shim with no host at all: 32-bit, and what an installer registers

Everything above drives an editor. Two scripts drive the shim where there is none, because the
32-bit shim has no editor on a development machine: 32-bit and 64-bit Office cannot be installed
side by side.

```powershell
dotnet publish src\Xlide.Vbe.Shim\Xlide.Vbe.Shim.csproj -c Debug -r win-x86
dotnet publish src\Xlide.Vbe.Shim\Xlide.Vbe.Shim.csproj -c Debug -r win-x64   # not while an editor holds it
tools\harness\Test-ShimLoad.ps1
```

`Test-ShimLoad.ps1` starts the Windows PowerShell of each width (`SysWOW64` for 32-bit) and, inside
it, loads the shim by path, takes the add-in's class factory from `DllGetClassObject`, creates the
add-in and calls it by name through IDispatch. A Debug shim also exports `XlideSelfCheck`, and the
script calls that: stages `layout`, `window`, `dispatch`, `typelib`, `fonts`, `picture`, `uia`,
`job`, `engine` and `webview`, each the product's own code
(`src\Xlide.Vbe.Shim\Diagnostics\SelfCheck.cs`). It registers nothing and starts no Office.

| Switch | What it does |
| --- | --- |
| `-Architecture x86\|x64\|both` | Which width. `both` (the default) also compares the two reports |
| `-Configuration Debug\|Release` | Release has no self-check, and having one fails |
| `-Stage a,b` / `-Skip a,b` | Run only these stages, or leave these out. `-Skip engine` for a tree with no packaged engine |
| `-InstalledLayout` | Load from a copy laid out as an installation: the 32-bit shim in `x86`, looking one folder up |
| `-Registered` | Load nothing by path; ask COM by ProgID and check which file each width was given |
| `-Shim <path>` | One library somewhere else. Needs one architecture |

Reading a report (kept in `artifacts\shim-load\<mode>-<width>.txt`): `ok` and `FAIL` are checks,
`same` is a fact both widths must report alike, `note` is context, and the last line is always
`end <n> failed`. A report that does not end that way is a process that died, and the line before
is where. The shim's own log for the run is in `%LOCALAPPDATA%\xlide_vbide\logs`, one per process,
and those count toward the twenty the shim keeps.

Things met while building it:

- **`Marshal.GetHRForException` in the probe poisons the next check.** It leaves the exception on
  the thread as its COM error, and the next automation object to fail without describing itself
  is reported in those words. The probe reads `Exception.HResult` instead.
- **The file system object never describes its failures**, so it cannot test the path that reads
  an exception record's strings. `Msxml2.DOMDocument.6.0` refusing a malformed XPath does.
- **`-InstalledLayout` copies the engine in**, on purpose. Without a copy the engine stage still
  passes, by walking up to `engine\dist`, and says nothing about the installed lookup.
- **The browser stage needs the page beside the shim**, so build the page before publishing.

`Test-InstallerWidths.ps1 -Installer <exe>` is for a CI runner and refuses to run anywhere else
without `-Force`, because it really installs: over whatever xlide the machine has, and over the
registration the dev loop depends on. It runs the installer silently, checks the files and keys of
both widths, runs `Test-ShimLoad.ps1 -Registered`, uninstalls, and checks nothing is left.

### A real Excel of each width, on a runner

`.github/workflows/office.yml` ("Office hosts") is the one place the editor runs inside a 32-bit
Office. Each of its two jobs takes a hosted runner, installs an Excel of one width, registers the
Debug shim of that width, and drives the editor there. The 64-bit job is the control: the same
steps where the product is known to work, so a red 32-bit job is about 32-bit.

```powershell
tools\harness\Install-OfficeOnRunner.ps1 -Width 32      # a CI runner only
tools\harness\Test-OfficeHost.ps1 -Width 32 -Shim <the registered shim> -Suites
```

`Install-OfficeOnRunner.ps1` downloads the Office Deployment Tool from Microsoft at a pinned
address, holds it to a pinned SHA-256 and to Microsoft's signature, and runs it with a
configuration for Excel alone in the width asked for. It then opens Excel once through automation
and closes it, and sets `VBAWarnings` and `AccessVBOM` for the user. **It accepts Microsoft's
license terms for Office** (`AcceptEULA`), and the Office it leaves is not activated, so it refuses
to run outside a CI runner without `-Force`. Nothing follows the pin automatically; the script's
header says how to move it.

`Test-OfficeHost.ps1` installs and registers nothing, so it runs anywhere an Excel and a
registered Debug shim of its width are. It starts a separate Excel on the scratch workbook, opens
the editor through the ribbon, and checks that the door answers healthy, that Excel and the shim
it loaded are the width asked for, and that the shim's own log says so. `-Suites` then builds the
debug fixture through the api and runs `Test-DebugApi.ps1`, `objbrowser-live-probe.mjs`,
`debugger-features.mjs`, `locals-hidden-rows.mjs`, `immediate-panel.mjs` and `com-leak.mjs`
against it: the suites whose code depends on the width of a pointer.

`LibraryMachine.ps1` is dot-sourced by both: `Get-LibraryWidth <file>` answers 32 or 64 from the
file's own header.

CI calls it for the 32-bit job only, with `-Depth Quick`: the load checks, `Test-DebugApi.ps1`
and `debugger-features.mjs`. `CI passed` waits on that job, so a pull request does not merge
while the editor does not come up in a 32-bit Excel. Started by hand
(`gh workflow run office.yml --ref <branch>`) it runs both widths and every suite, which is what
a release wants. It rests on a download from Microsoft's servers and an unactivated Office
coming up unattended, and both fail now and then: when that is what failed, run the job again
(`gh run rerun <run-id> --failed`). It
uploads a screenshot, the shim's logs and everything each suite printed as `office-32` and `office-64` whatever the outcome,
because a dialog nobody answered looks like a timeout from everywhere but the screen. When the
analyzer pin moves, the commit written in `office.yml` moves with it, as in `ci.yml`.

---

## 4. Where the api stops

These are not oversights; they are the boundary.

| The api cannot | Because | Instead |
| --- | --- | --- |
| Start or stop Excel | It lives inside the process it would have to start | `Start-Excel.ps1`; no trust setting needed |
| Open, close or save a workbook | The door drives the EDITOR, not the host application | Excel's own object model; not gated |
| Answer a QUESTION dialog automatically | Deliberate. It declines or acknowledges; it never agrees | `dismiss(button)` by name, when you know |
| Send real mouse or keyboard input to the page | Synthesised DOM events do not reach the editor's own mouse handling | CDP, section 6 |
| Reach a second Excel process | One door per add-in session | `discover()` lists them, each with its own port |
| Reach a Release build nobody turned on | It ships shut, and the switch is in the UI | The agent card's toggle, by hand |

---

## 4a. "Trust access to the VBA project object model"

**Neither the add-in nor the normal harness needs it. Drive with it OFF.**

That setting - Trust Center → Macro Settings → *Trust access to the VBA project object model*,
`HKCU\Software\Microsoft\Office\16.0\Excel\Security\AccessVBOM` - is a barrier on the way IN from
outside. It gates `Workbook.VBProject` and `Application.VBE` when they are reached from
**automation**: another process, or VBA code, asking Excel for its VBA project. Off, those raise
1004, *"Programmatic access to Visual Basic Project is not trusted."*

| | Needs it | Why |
| --- | --- | --- |
| The add-in | **no** | It is a VBE add-in. The host hands it the `VBE` object at `OnConnection`, so it is already inside; it never asks Excel for a project. Every project access in `src/` is `VBE.ActiveVBProject`, never `Workbook.VBProject` |
| The xlide api | **no** | The door runs inside the add-in's own process and calls the same objects |
| `Start-Excel.ps1` | **no** | Opens the editor through `CommandBars.ExecuteMso('VisualBasic')` - Excel running its own ribbon button - not through `$excel.VBE` |
| `Start-Word.ps1` | **no** | Start-Excel's twin for Word (2026-08-19): same window-attach on `_WwG` (shared with the fixture generator through `WordAttach.psm1`), same ribbon command, scratch.docm by default; `-Fresh` closes only this harness's Words - by command line first, COM second, as Start-Excel does (2026-09-19) - and `-Separate` (`/w`) gives the fixture a process of its own beside anyone else's Word (2026-09-10) |
| Building a fixture | **no** | `api.component()` adds, renames and removes from inside |
| Reading a module back | **no** | `api.readModule()` reads the real object model, from inside |
| Running a procedure | **no** | `Application.Run` is not gated (measured) |
| `New-RenameFixture.ps1` | **yes** | Predates the `component` route and still uses `$book.VBProject` |
| Verifying WITHOUT the add-in | **yes** | See the warning in section 5 |

This is worth caring about twice over: needing a security setting changed before a product works
is a real adoption barrier, and xlide does not have one - and a harness that leaves the setting off
is a harness that cannot be blamed for what a macro does while it runs.

**Writing a check in the PowerShell probes.** `Test-DebugApi.ps1` and its three siblings share a
`Check name { ... }` helper, and its contract is that **the block's LAST value is the verdict**;
anything else the block writes is printed under that check as its detail. Write freely to explain
a failure - where the caret actually was, which routes drifted - and end on the boolean. It was
`$result = & $test` until 2026-09-19, which collects the whole output stream, so a block that
explained itself returned a non-empty array and reported PASS for having something to complain
about (lessons.md 89).

**Verified 2026-08-07, with the box unticked and `AccessVBOM = 0`:**

| | |
| --- | --- |
| `Workbook.VBProject` from automation | **null** - refused |
| `Application.VBE` from automation | **null** - refused |
| xlide loading, surface up | **yes** (seen on screen) |
| `doctor` | healthy, no findings |
| `state` | named the shown module and its workbook |
| `readModule("Helpers")` | 442 characters of real code |
| `problems`, `compile` | answered; `compile` drove the VBE and read back its error |

The add-in was reading and driving the VBA project throughout, from inside, while nothing outside
could reach it at all.

> **The refusal is a NULL, not an exception** - at least through PowerShell's COM binder.
> `$excel.VBE` simply evaluates to nothing, so a probe written as `try { … } catch { }` reports
> success and prints an empty string. Test it as `$null -eq $excel.VBE`, or the experiment says
> the gate is open when it is shut.

To reproduce: untick the box, close Excel completely, open a macro workbook and press Alt+F11
(the harness cannot open the editor for you - `$excel.VBE` is exactly what is refused; Excel's own
ribbon button, `CommandBars.ExecuteMso('VisualBasic')`, is not). Tick it back afterwards to get the
harness working again.

---

## 5. COM, and how little of it is left

**Everything a harness normally needs works with the trust setting OFF.** Only the ungated part of
Excel's object model is used, and the rest goes through the door.

| Job | How | Trust setting |
| --- | --- | --- |
| Start Excel | `Start-Process EXCEL.EXE <workbook>` | not needed |
| Attach to Excel | `AccessibleObjectFromWindow(EXCEL7, OBJID_NATIVEOM)` | not needed |
| Open the editor | `$excel.CommandBars.ExecuteMso('VisualBasic')` | not needed |
| Open, close, save a workbook | `$excel.Workbooks…` | not needed |
| Run a procedure | `$excel.Run('Module.Proc')`, or `api.immediate()` | not needed |
| **Build a fixture** | `api.component("add"/"rename"/"remove")` + `api.writeModule()` | **not needed** |
| **Read a module back** | `api.readModule(name)` - the real object model, read from inside | **not needed** |
| Compile and read the errors | `api.compile()` | not needed |

**Read `started` on a compile before you trust `compiled`.** The editor has no positive report to
give: it answers a compile with a modal or with nothing at all, so `compiled` means "no dialog
appeared, and the command that would have raised one actually ran". Until 2026-08-11 it meant only
the first half, and a greyed Compile item therefore reported a clean project - which matters
because `debugger-features.mjs` uses this as the precondition for everything after it.

Building a fixture through the door:

```js
await api.component("add", { kind: 1, name: "Helpers" });   // 1 standard, 2 class, 3 form
await api.component("add", { kind: "class", name: "Account" });  // the words work too
await api.writeModule("Helpers", source);
…
await api.component("rename", { name: "Helpers", newName: "Aides" });
await api.component("remove", { name: "Aides" });
```

`name` comes back as the component actually ended up named, not as it was asked for. A name the
editor refuses outright - `Circle` belongs to the Excel object library - is reported as a refusal
**and nothing is added**, so a failed name never leaves a stray `Module1` behind.

> A `Run` against a project that does not compile fails for a reason that has nothing to do with
> what you asked. Check `compile()` first, or your experiment is measuring the wrong thing - which
> is exactly how a shadowing question got answered wrongly on 2026-08-07 before being redone in a
> workbook of its own.

### ⚠️ The part that still needs the trust setting

> ## ⚠️ Requires "Trust access to the VBA project object model"
>
> **Everything below needs that box ticked in Trust Center → Macro Settings. Nothing above does.**
>
> **Consider carefully before turning it on.** It is off by default for a reason: with it on, ANY
> macro or automation running as you can rewrite the VBA of any open workbook. That is the
> mechanism of the self-replicating macro virus, and it is why the setting exists at all. Turn it
> on for a session that needs it, and turn it back off.

The list of things that USED to need it keeps shrinking. On 2026-08-12 three left at once: the
host-originated close of a hidden pane (`pane?action=closeNative`), and hiding and reshowing the
editor window (`frame?action=close|show`) - each previously reachable only through
`Application.VBE` or window messages from outside, each now a route the gate drives with trust
off. On 2026-09-10 the Object Browser's live checks followed: its lifecycle rides those frame
routes in `window-routes.mjs`, its icon is `state().paletteIcon` in `objbrowser-live-probe.mjs`,
and the harness leg that hid the editor through `Application.VBE` is retired. What remains
behind the setting is below.

**Reaching the project from outside the add-in.** `Workbook.VBProject` and `Application.VBE`, from
a script rather than from inside:

```powershell
$project = $book.VBProject                  # null without the setting
$code = $project.VBComponents.Item('Helpers').CodeModule
$text = $code.Lines(1, $code.CountOfLines)
```

There is exactly one reason left to want this, and it is a good one: **verifying without trusting
the thing under test.** `api.readModule` reads the real object model, but it reads it through the
add-in. When the question is "did the add-in actually do what it said", an answer that comes back
through the add-in is weaker evidence than one that does not - and that distinction found two real
defects on 2026-08-06.

`tools\New-RenameFixture.ps1` no longer takes this route: it builds its nine modules through the
door and needs no trust setting at all. Its three phases are worth copying for any fixture -
Excel makes an empty `.xlsm` (automation is fine for that, no add-in needed), `Start-Excel.ps1`
opens it properly so the add-in loads, and `tools\harness\build-fixture.mjs` writes the components
through the api.

> **The refusal is a NULL, not an exception**, at least through PowerShell's COM binder. `$excel.VBE`
> simply evaluates to nothing, so `try { … } catch { }` reports success and prints an empty string.
> Test it as `$null -eq $excel.VBE`, or your experiment will say the gate is open when it is shut.

---

## 6. What needs CDP

`state()` reports `devtoolsPort`. `http://127.0.0.1:<port>/json/list` gives the page target.

**Real input.** The editor's mouse handling does not see synthesised DOM events, so a context
menu cannot be opened with `dispatchEvent`. `Input.dispatchMouseEvent` is a trusted event and
does:

```js
await send("Input.dispatchMouseEvent", { type: "mousePressed",  x, y, button: "right", buttons: 2, clickCount: 1 });
await send("Input.dispatchMouseEvent", { type: "mouseReleased", x, y, button: "right", buttons: 2, clickCount: 1 });
```

**Reading what that opened.** The editor's menus render inside a **shadow root**, so a
document-only query finds nothing and reads as an empty menu. Walk the roots:

```js
const roots = [document];
document.querySelectorAll("*").forEach((n) => { if (n.shadowRoot) { roots.push(n.shadowRoot); } });
```

---

## 7. Traps, each paid for once

**A fresh VBE in another host holds a tab nobody focused.** In Word, opening the editor and a
pane entirely through the api leaves the workspace with the tab open and ACTIVE - `layout`
says so - while no editor has focus: `ui.focus.model` reads empty, and every position-taking
action (`completions`, `hover`, `signature`) answers "nothing open", because they resolve
against the active editor. DOM focus and `focusEditor` do not cure it; the page's own tab
click does: `act?do=activate&module=X&project=Y`, after which the same probes answer normally
(paid for on 2026-08-19, proving Word's ThisDocument offers Word.Document's members).

**`/eval` answers are encoded twice.** The browser returns a result as JSON, so a script that
builds its answer with `JSON.stringify` comes back quoted twice - and one parse leaves a string
that reads as an object right up until every property of it is `undefined`. That reported `false`
for working code twice in one day. Use `api.ask()`, or the reply's `value`.

**Documents are not tabs.** The page holds a module's text once it has been **activated**, not
because its pane is open: a workspace opened onto eight modules holds one. `documents()` shows
the difference. An empty peek window and a blank editor pane were both this.

**Display name is not project id.** The page names a workbook the way it is shown
(`RenameFixture.xlsm`); the object model wants the project's identity. Routes taking a project
from the page convert with `ProjectIdFromDisplay`. Forgetting it makes `FindComponent` quietly
find nothing.

**The rename fixture deliberately does not compile.** `Helpers` and `Rival` each declare a public
`Recalculate` and `Consumer` calls it bare - that ambiguity is what the fixture is FOR. Never
compile it as part of a wider experiment, and never take a `Run` failure against it as evidence
of anything.

**A write can fail and the reply will not say so.** `writeModule` answers the same way whether the
module took the text or not; the refusal is in the LOG. Building a fixture on unchecked writes
produced one with an empty `Rival`, so the duplicate `Recalculate` was not there, so it no longer
exercised the collision it exists for - and it looked fine. Read the line count back from
`project()` after writing anything you are going to make claims about. (The cause of that
particular failure is fixed: an empty module's baseline splits into one empty line, so the write
asked to delete a line from a module that had none, and the editor refused the whole thing.)

**PowerShell 5.1's `-Encoding utf8` writes a BOM.** `JSON.parse` refuses one, and names a
character that does not appear to be in the file. Use
`[System.IO.File]::WriteAllText($path, $json, (New-Object System.Text.UTF8Encoding $false))`.

**A stale engine executable answers "Unknown method".** The add-in runs
`engine\dist\xlide-engine.exe`; `npm run build` writes only the bundle. Three features were
reported verified and were not. The gate now fails when any engine source is newer than the
executable.

---

## 8. A session, end to end

```bash
tools\harness\Start-Excel.ps1 -Workbook artifacts\fixtures\RenameFixture.xlsm -Fresh
```

```js
import { open } from "./xlide-api.mjs";

const api = await open({ project: "RenameFixture.xlsm" });

const health = await api.doctor();
if (!health.healthy) { throw new Error(health.findings.join("; ")); }

await api.guard(true, { forget: true });        // unattended: clear notices, report them

await api.caret(7, { module: "Watcher", column: 13, project: "renamefixture.xlsm" });
await api.until("window.xlideBridge.workspace.activeEditor().getPosition().lineNumber === 7");

await api.ask(`(function () {
  window.xlideBridge.workspace.activeEditor().trigger('probe', 'editor.action.peekDefinition', null);
  return 'fired';
})()`);

await api.until("!!document.querySelector('.monaco-editor .reference-zone-widget')");

const drew = await api.ask(`JSON.stringify({
  title: (document.querySelector('.monaco-editor .peekview-title .filename') || {}).textContent,
  lines: document.querySelectorAll('.monaco-editor .reference-zone-widget .preview .view-line').length
})`);

console.log(drew, "shown module still", (await api.state()).shownModule);

const guard = await api.guard(false, { forget: true });
if (guard.cleared.length) { console.log("the guard swallowed:", guard.cleared); }
```

Read the result **out of the VBA project through COM** when the claim is about the project, not
out of the editor's report of what it did.
