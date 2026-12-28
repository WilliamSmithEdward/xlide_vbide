# Build status

Updated 2026-09-29, for v0.20.2.

A short snapshot, and deliberately shorter than it was: this is the one document whose only job
is to be true today, and the version of it that described v0.3.0 was still claiming a menu bar
four days and three releases after the fact. Everything that belongs to another document has been
left there. The newest handover (the highest-dated `docs/handoff-*.md`) is what happened and what
is next, [decisions.md](decisions.md) is the choices that would be expensive to reverse,
[lessons.md](lessons.md) is the findings behind them, and [xlide-api.md](xlide-api.md) is the
door. If a fact lives in one of those, it does not live here.

## What the product is

A native COM add-in (NativeAOT, so no .NET runtime is required inside Excel) that loads into the
Visual Basic Editor and replaces its visible surface with a WebView2 page running Monaco. The
native editor keeps running underneath as the text of record, the compile target, and the
debugger; an out-of-process engine supplies diagnostics, completions, and hover.

## Where it is

- **The surface is the whole visible editor.** A toolbar, module tabs, and 17 dockable panes:
  Explorer, Properties, Outline, Problems, Immediate, Locals, Watch, Tests, Changes, Source
  Control, Tags, Bookmarks, Regions, Breakpoints, Call Stack, Call Hierarchy, and Profiler.
  The Object Browser
  is a floating themed window of xlide's own. Nothing native shows through the canvas.
- **There is no menu bar.** All ten of the editor's menus are suppressed; the Settings gear menu
  and the VBA tools wrench menu on the toolbar hold XLIDE's tools and the dialogs that are
  genuinely the editor's own. Everything the other
  menus carried has a home: modules are added from a plus on each project row in the tree and
  removed from the module's own right-click menu, import and export are the sync dialog, and
  running, stepping, compiling and Design Mode are toolbar buttons.
- **It installs from one executable.** `installer\build.ps1` produces `xlide-setup.exe`, 31.6 MB,
  per user, no administrator rights, nothing required beforehand. It refuses to build without a
  language engine or a built page. A pushed `vX.Y.Z` tag builds it in CI
  (`.github\workflows\publish.yml`) from the analyzer commit in `.github\analyzer.json`, scans
  it, signs its build provenance and creates the release; `tools\release.ps1` is gone.
- **A release builds the engine from a PINNED analyzer.** The engine bundles the editor
  extension's analyzer from the neighbouring checkout, which is a working tree somebody is
  usually working in - and three releases were blocked or contaminated by that. `v0.17.0` was the
  third: the gate packaged an engine at 17:00 and two of the owner's in-progress files, saved at
  16:58, were inside it, so a green gate was a verdict about bits nobody meant to ship.
  `tools\Pin-Analyzer.ps1 -Ref <commit>` copies that repository's object store, checks out the
  commit, and verifies the result is pristine; `XLIDE_ANALYZER_ROOT` then points the engine build
  and every currency check at the pin instead of at the working tree. Unset, everything builds
  against the checkout next door as before, which is what day-to-day work wants. The build
  redirects its analyzer imports through an esbuild resolver, which is what makes the pin real:
  for one release it only silenced the guards while esbuild went on reading the working tree, and
  v0.17.0 shipped that tree rather than the pinned commit (lessons.md 90). Check a pinned build by
  what it READ - the metafile's inputs - not by whether the guard went quiet. The engine's
  typecheck follows the same redirect (`engine\check-types.mjs`) and proves from its program's
  files that it read the pin; unpinned it is plain `tsc --noEmit`, as CI runs it (lessons.md 97).
  So does the page's vendored copy of the spec's typing helpers: `npm run spec:sync` copies from
  the pin, and the gate's `vendored spec` step compares against it.
- **The window is xlide's**, caption and icon, retaken whenever the editor rewrites its own and
  put back when the add-in unloads.
- **The explorer has two layouts.** Tree is the flat list by kind; Folders groups modules by the
  `'@Folder("Parent.Child")` comment at the top of each one, the Rubberduck convention, read
  from every module opened or not and moved on the typing pause. Both follow the editor under
  the one setting. The status bar names the procedure the caret is in, held to the editor's own
  ProcOfLine line by line, and the tree marks its row (#23).
- **Break mode prints locals, supports hover data tips, and forwards Immediate commands.**
  `? counter` answers from the Locals snapshot and safe break-mode hover tooltips inspect
  variables and simple member chains without calling procedures; arbitrary Break-Mode expressions
  can be evaluated through the native Immediate channel / free-edit mode without injecting a
  temporary procedure (#21).
- **Cross-application code is understood, because the project's references are.** A workbook
  that references Word compiles `Dim wd As Word.Application`; the analyzer resolves Word's types
  when it is told about the reference, and reports `missing-library-reference` - an error - when
  it is not. The engine knew only the host, so that error was drawn over correct code in every
  project that automates another application. The add-in reads the live project's References and
  sends their GUIDs on the seed; the GUID is the library's identity and the analyzer's own table
  says which one is Word, so nothing here holds a list to fall behind, and a library upstream has
  no model for is ignored rather than guessed at. Broken references are left out, because the
  compiler cannot use them either, and the `project` route lists every reference with its
  `broken` flag so the two cases can be told apart.

  **And the error carries the fix that ends it.** `Add a reference to the Word object library`
  sits on the finding, ahead of the suppression, and adding it is a COM call into the VBE's own
  References collection rather than a text edit - so it travels as a command the host performs,
  down the same channel the attribute fixes use. No version goes with it: the host binds the one
  it has installed. The `reference` route applies the fix a named finding offers, so nothing
  about type libraries is written down on this side and a caller cannot ask for a reference the
  product would not have offered.

  It is one list for every feature, which took finding: the same references reach completion,
  hover, signature help, canonical casing and semantic colouring through one request builder, so
  `wd.` offers Word's 183 members rather than the error going quiet while the completions stay
  empty. And they are LIVE - tick a library in the References dialog and the findings move
  without the module being touched, which needed the reference set inside two separate sameness
  gates that had only ever compared text ([lessons.md](lessons.md) finding 92).

  A library the analyzer has no model of is read from its type library on this machine, and
  its constants are bare names wherever the library keeps them: in an enum, or in a module
  (#280, 2026-12-06). CDO keeps `cdoSMTPServer` and the other configuration names as strings in
  its `CdoConfiguration` module, and until then every one of them read as undeclared.
- **Annotations control the hidden attributes.** `'@PredeclaredId`, `'@ModuleDescription`,
  `'@Exposed`, `'@Description`, `'@DefaultMember`, `'@Enumerator`, `'@ExcelHotkey` and
  `'@VariableDescription` (the Rubberduck convention) are read from the code, compared with what
  the saved module carries, and the drift is filed in the Problems pane with quick fixes: apply
  the module's annotations now, add the missing annotation, or take the attribute away. A save
  and a sync import apply on their own, under one setting. Applying exports, rewrites only the
  attribute lines, and imports the module back without the surface moving (decision 17); the
  analyzer hears about a predeclared class the moment it is applied. [attributes.md](attributes.md).

- **Access is a host like the others now.** The editor always loaded there; the Immediate window,
  the test runner and the test support module did not work, for three reasons that were only ever
  Access's - its application object is reached off its own frame rather than a document window,
  its `Application.Run` takes a bare procedure name where Excel wants the file and Word the
  module, and it writes an `Option Compare` line into every module it creates, which collided
  with one the generated runner declared and stopped the whole project compiling
  ([lessons.md](lessons.md) finding 72). A database is no document, so source control's dirty
  check and save are the project's own Saved flag and the editor's Save there (finding 80). It
  has a fixture and a live suite in the gate, and so does Word now, which had a launcher and
  nothing to open with it: its first fixture found that a Word project names Word's save-time
  temp file as its own after every save, and every reader of a project's file goes through one
  resolver for it (finding 81).

- **The code behind an Access form knows its form (#240).** A form or report is an object in the
  database, not a component of the VBA project: the VBE lists `Form_Orders` as a document module
  and says nothing about its controls. The engine reads them from the saved database, with the
  reader the editor extension uses, so `Me.` offers the form's members, its controls and a bound
  form's fields, a bare control name binds, and the code bar lists the form's objects and writes
  the event the native list would (`Form_Load`, a text box's `BeforeUpdate`, a button's `Click`).
  A database that cannot be read, or a design added since the last save, still types the module
  as an Access form by its name and leaves its controls unknown, which reports nothing. The
  project is seeded again when the file's size or write time moves. `engine/test/access-forms.mjs`
  holds it headlessly on the analyzer's own databases.

- **Source control is git.exe behind the export folder.** A Source Control pane whose rows are
  the project's modules live against the branch head; a commit that is save, then export, then
  `git commit --only` of the ticked rows, and Undo on the head's row that takes the commit back
  into the rows and its message into the box; history with Open this version and Restore, a
  restore landing as a Changes round; blame at the end of every committed line of the active
  module; a branch select whose pick is a checkout followed by an import, refused over a dirty
  project, ending in New branch... and listing the remote's branches after a fetch; Fetch and
  Push that answer git's words, and a Pull with a checkout's shape - the merge, then the import
  into every open project the repository holds, a conflict shown as the conflicted state. The
  divider between the rows and the comparison drags. The folder is remembered per project as
  `Repository` in sync.json, a field of its own. git is not bundled: Git for Windows installs per
  user, its credential manager is the login story, and a machine without it gets an empty state
  naming the download. One brain with the `scm` route, driven by `scm.mjs` against a fixture of
  its own. [source-control.md](source-control.md).

- **Lenses above procedures** (2026-11-27). Run test and Debug test over every `@xlide-test`
  procedure the runner lists, going where the Tests pane's own buttons go, and over every
  procedure a count of its uses that opens xlide's references list. A count is asked only for a
  lens the editor shows, kept until the analysis moves, and asked again then, so a use added in
  another module reaches a module nobody touched. `editor.codeLens` turns them off, and off
  asks the host nothing. Read and pressed through `ui.lenses` and `act("lens")`; `lenses.mjs`
  holds what is drawn to what is planned and a count to the list. Measured on PerfFixture with
  the Debug shim: an open asks three counts, the ones on screen, whether the module plans 12
  lenses or 7,200, at 17 to 30 ms a count; the editor's zone per lens line adds about 1 ms to a
  keystroke at 1,250 lens lines and 5 ms at 7,200, the 64,803-line module.

- **Minimap switch** (2026-12-06, #283). `editor.minimap` hides the minimap at the right of
  the code editors, default on. One setting for every editor group: Toggle Minimap in the
  command palette or Show the minimap in Settings hides it in every group at once, in each
  group split off afterwards and in a past version's tab, and the settings file keeps it across
  a reload and a restart. Read through `ui.minimap`, the width each group's editor laid out;
  `minimap.mjs` drives the palette, the dialog and the route across split groups and a reload.

- **An edit re-checks the modules it changed, not the project** (2026-12-06, after #276). A
  module's findings are reused while its text and what the other modules lend it are unchanged,
  and that comparison counted where each declaration sits in its own module. A line typed near
  the top of a module, or anywhere in a class or form, moved those positions and re-checked every
  module: 10.5 s a pass on a 240-module Access database, now 2.8 s. Positions are left out of the
  comparison; the analyzer's oracle corpus, 4,545 modules with every other module shifted, gives
  identical findings. `edit-reuse.mjs` holds the reuse to a ratio and checks that a changed
  signature still reaches the caller.

- **A seed updates the project index instead of rebuilding it** (2026-12-06, after #276). Every
  seed built the index of the whole project from nothing, parsing every module, before the
  first module of a pass could be answered: 1.1 s of every pass on a 240-module Access database.
  The engine now keeps each project's index and hands it only the modules whose text or facts
  moved; a changed list of modules still builds it fresh. Live on that database an edit's pass
  is done 2.3 s after the write, and the edited module is the only one over 50 ms.
  `index-reuse.mjs` compares every module's findings after a run of edits with the same project
  seeded fresh. One kind of edit is left out of it: a class losing a Property Let leaves a
  caller's findings stale in the analyzer's own reuse, filed as xlide_vscode#1761.

- **A seed that changes nothing keeps every module's fingerprint** (2026-12-06). Each module's
  findings are reused against a fingerprint of what the rest of the project lends it, and those
  were made again for every module after every seed: half a second of a pass on the 240-module
  Access database, the same after a reseed that changed nothing. Such a seed now keeps them, and
  the 240 requests of that pass took 23 ms where they took 594 ms. After an edit they are still
  made again, since the analyzer cannot say which modules a change reaches; the digest that
  makes them hashes names in place now, a sixth to a third faster. `index-reuse.mjs` holds the
  unchanged pass to a ratio of the pass after an edit, and compares its findings with a fresh
  seed.

- **No block comments in a VBA editor's palette** (2026-12-06, #287). VBA comments a line at
  a time with an apostrophe, so Toggle Block Comment and Fold All Block Comments are withdrawn
  from VBA editors: the command palette leaves them out and their keys do nothing there. The
  line comment commands are unchanged, and the form markup editor keeps its block comment.
  `act editorAction` answers "not available here" for either id in a VBA editor.

- **A closed editor stays closed through a Save As** (2026-12-03, #190, reported by
  @indepndnt). With the editor's window closed and the Immediate panel showing, the host's poll
  keeps publishing the tab list; a Save As in Excel renames every tab in it, the page asks for
  one to be activated, and showing the native pane showed the whole editor, a second after the
  save. A request that arrives while the window is closed now reaches the surface and leaves
  the native pane alone. `Test-SaveAsKeepsEditorClosed.ps1` is the last step of the live
  gate.

- **The native editor gets its own arrangement back** (2026-12-03, #191, reported by
  @yarecky1). A session hides the editor's Project Explorer, Properties and Immediate windows
  and every toolbar, and puts the form designer's Toolbox down, and the editor saved that as
  its own when Office closed. Turning the add-in off left an editor with nothing in it, and a
  form designer with no Toolbox. A session now writes down what was showing
  before it hides anything (`nativeLayout` in `ui-state.json`, and on `doctor`) and shows it
  again when it stops: Office closing, the Add-In Manager unloading it, a cancelled shutdown's
  revival. The host saves its arrangement after it tells its add-ins, so the next editor opened
  without the add-in is the one the developer had. `NativeLayout.Begin` decides which account
  wins when the record and the editor disagree: after a restore the editor is the truth, after
  a session that died the record is kept, and an editor an earlier version emptied is taken to
  be the shipped arrangement (Project Explorer, Properties, the Toolbox, the Standard toolbar).
  The Toolbox shows only while a designer has the focus, so it is not read at the start: each
  place that puts it down says so (`NativeToolbox`), and that is what adds it to the record.
  - Not done: the Object Browser is not shown again. A Locals or Watch window that was docked
    is docked back into the main window, which need not be the place it had.

- **A second read, over the panes** (2026-12-04). Each failed on the old page first unless
  it says otherwise:
  - Source Control: a project picked while a read was in flight got the first project's
    rows, branch and remote under its own name, and Commit would have sent the first's
    module names to it. An answer for a project no longer picked is dropped and asked again.
  - Tests: the outcome chips answered a pointer only. Enter and Space toggle them.
  - Bookmarks: the row menu's Clear All cleared every file's marks while the list was
    narrowed to one. It is the bar's button now, and says which it will do.
  - Properties: a value typed into a row with a list or a colour picker was never sent.
    Enter and leaving commit it, Escape puts the value back.
  - Properties: every republish added a scroll listener for each list row and removed
    none. One listener now. Fixed by reading; not measured.
  - Immediate: a statement that prints nothing left the prompt waiting, and the next
    Debug.Print from anywhere pulled the focus out of the code editor.
  - Find: a module's Find All table stayed up under Project scope, where its rows did
    nothing. An answer asked in a scope since left is dropped too (by reading).
  - Colour picker: the arrows walked the palette and nothing could be picked without a
    pointer; Escape left the focus on the page.
  - `pane-keys.mjs`, `colour-keys.mjs`, `twin-panes.mjs`.
- **An empty editor group can be closed** (2026-12-04, #222). A saved split comes back
  empty, held for the next document opened in it, and until now stood until a tab had
  been dragged in and out again. Its strip carries a close control while it is empty and
  not the only group. The api: `act closeEmptyGroup`, and `closable` on each of
  `ui.workspace.groups`. `empty-group-close.mjs`, 10 checks, 5 of them red on the old page.
- **The rest of that read, each failing on the old page first** (2026-12-04, #222):
  - Editor tabs: a tree row dropped just right of its own tab moved the tab one place
    along. A reorder carried off the strip and released over nothing left the strip in
    the dragged order while the group kept the old one. A strip redrawn under a drag (the
    active tab or a count changing) left the group holding the dragged tab twice.
    `tab-order-page-probe.mjs` holds all three, in the gate's headless probes.
  - Explorer: procedure lists were filed by module name alone. With two workbooks each
    holding a `Helper`, unfolding one listed its procedures under the other, and the
    other's later answer replaced both. Filed by project and name, and an answer for a
    module that is no longer the unfolded one is dropped.
  - Extract dialog: an extraction answered after its dialog was cancelled closed whichever
    extract dialog was standing by then. A dialog acts only on its own answer.
  - Code zoom: at an interface text size above 13 the lowest zoom levels asked the editor
    for less than the 6 pixels it will draw, so at size 20 every level under 77% looked
    the same while the status bar counted down to 50. Stepping stops at the lowest level
    that still draws smaller, and the status bar shows the level drawn. The stored
    setting is left alone.
  - Light theme: the count on an inactive pane tab was 4:1 through the tab's dimming. A
    darker pill holds 4.7:1.
  - Not changed: the quick-fix dry-run memo in `engine/src/dispatcher.ts`. No input was
    found that makes it answer for the wrong text.
- **Six more from the same read, each failing on the old page first** (2026-12-04, #222):
  - Object Browser: closing it hides it, and everything it had fetched was shown for the
    rest of the session. A Sub written since was missing and a workbook opened later was
    not in the picker. Projects are asked again on every summons; referenced libraries are
    not.
  - A tab split off to another group arrived at line 1. Its caret and scroll go with it.
  - A split whose last tab was closed came back as an empty group on the next page load,
    one more each time: the arrangement was saved when a group was made and not when one
    dissolved. An empty group already saved this way stays until a document is opened in
    it.
  - Escape on a confirm opened from inside a card closed both. Only the card on top
    answers a key now (`modal.ts`).
  - Update dialog: every progress message rebuilt the card, so Cancel was a new button
    five times a second and lost keyboard focus. Progress moves the bar and the sentence.
  - The api reported 0 problems for every Explorer row (`ui().explorer`): it read the
    counts by bare name where the tree files them by project and name.
- **Answers that arrived late, and names without their project** (2026-12-04). Each was
  reproduced against the old page, then the fix:
  - Import and export: picking another project while a plan was being worked out put the
    first project's folder back in the box, and the new project was planned against the
    first one's files. An answer to a question that has since changed is now discarded.
    Space on a row's checkbox ticked the selected row, not that one.
  - Explorer: Enter on a module row opened by bare name, so with two workbooks open it
    opened the shown workbook's module of that name.
  - Panes: a pane dropped on a neighbour's edge, out of a group that held nothing else,
    joined the neighbour's tabs (the target was a path read after the removal renumbered
    the tree). A drag released over nothing left the tab in the last strip it crossed.
    `pane-drag-page-probe.mjs` holds both, in the gate's headless probes.
  - Changes: the comparison being read was replaced by the idle hint on the next re-read,
    which follows every write. A re-read asked for while one was in flight was dropped, so a
    file picked then listed the other file's rounds.
  - Problems and Tests: "Current Module" went blank when the last tab closed and came back
    as All Modules.
  - Light theme: an info row's "i" in Problems was the dark theme's blue, 2.9:1. The red
    count badges are darker in dark, 5:1 under white where they were 3.6:1.
  - Not done: a count badge on an inactive pane tab is dimmed with the tab and reads about
    4:1 in light. `theme.mjs` reports it only when a count is showing.
- **Page defects from a read of the stylesheet and the dialogs** (2026-12-04). In the light
  theme the form designer's Toolbox, its grid, snap and tab-order buttons and the collapse
  chevrons were #1b1b1f on #1e1e1e, 1.03:1: they read three variables (`--xl-editor-bg`,
  `--xl-border`, `--xl-accent`) that nothing defined, so light kept the dark fallbacks. The
  new-branch dialog had no padding. Escape on a Settings "i" closed Settings and not the
  tooltip, because the dialog's captured listener ran first (a control now marks itself
  `data-escape-first`). An emptied number field in Settings applied its minimum. Ctrl+wheel
  stepped the zoom on every wheel event, so a touchpad pinch ran it to an end of its range:
  it steps by travel now (`wheeltravel.ts`). Smaller: the Locals and Watch header was
  see-through over scrolled rows, a focused References row had no ring, the Tests pane's Run
  and Debug buttons stayed invisible under keyboard focus, and a Tab Order row and the status
  notice wrapped or pushed where they should end in an ellipsis. The search widget's fixed
  460px minimum put it outside a split group narrower than about 510px, with the replace
  chevron and the start of the Find box cut off: it takes the group's width there and its rows
  wrap.
- **An update asks once, closes the Office applications itself, and opens the one it came
  from again** (#262, 2026-12-05). An update runs the installer from inside the Office host,
  so the installer is the host's child. Pressing F asked the runtime to end the host's
  process tree, and the runtime refuses a tree that holds its caller, so the one case the key
  was offered for was the case it failed in. The installer now ends the host and what it
  started and spares itself, what it stands on and its own console
  (`ProcessTree.KillSparing`). The update no longer waits on a key at all. A verified
  download stops at a new phase, `ready`, and the dialog asks: installing closes every open
  Office application, "Any unsaved work may be lost. Proceed?". Close and install
  (`update?action=proceed`) starts the installer with `--close-hosts`, `--reopen` and
  `--reopen-file`; it closes the applications, installs, and starts the one named again on
  the project that was on screen, when that is a file on disk. It reopens only an Office
  host, and a failed install reopens nothing and keeps its window up. Not now leaves the
  download and the question for the next Check for updates. An install started by hand keeps
  its prompt. Tested with real processes in `ProcessTreeTests` and through `update.mjs` up to
  the installer's start; the installer's own close-install-reopen has not been run against a
  real host, because running it replaces the registered development build.
- **Find and replace take a pattern, and text that spans lines** (#259, 2026-12-05). The find
  box has a `.*` toggle that reads the query as a regular expression, and both boxes take
  several lines: Ctrl+Enter is a new line, pasted lines stay lines, and the box grows to six
  before it scrolls. A pattern's replacement can name what was captured, in the notation of
  VS Code's find box: `$1` to `$99`, `$&`, `$$`, `\n` and `\t`. A pattern that does not parse
  is said to be invalid in place of "No results", and a Replace All with one asks nothing of
  the host. Module scope is matched by Monaco in the page and is one undo step; Project and
  All are matched by the engine, which now answers each match's range, the text it matched
  and what it becomes. The host writes those ranges from the last to the first and matches
  nothing itself: it had its own plain-text matcher for the replace, which is why a second
  kind of query could not be added to one side only. A range whose text is no longer what
  the engine matched is left alone. A pattern that backtracks without end, such as
  `(.*)*x` over a line with no x, is stopped and refused in words ("This pattern takes too
  long to match"): in the module a worker runs the pattern first and is ended after a second
  (`ui/editor/src/patternguard.ts`), and the engine runs Project and All under the vm's
  timeout of two seconds, after which it still answers. Before 2026-12-05 the first froze
  the page and the second took the engine with it. A list of matches stops at 500 and says
  so; a Replace All takes up to 20,000 in one pass and says when more remain, where it used
  to stop at the list's 500 and report that none were left. Covered by
  `engine/test/search.mjs`, `ui/editor/test/searchreplace.mjs` and
  `tools/harness/search-features.mjs`.
- **Color themes, and a Theme list in sections** (#265, 2026-12-05). The Theme setting takes
  fifteen more names, all dark: Midnight, Forest, Ember, Orchid and Harbor, and ten two-color
  themes from Navy and Silver to Royal Blue. In Settings the list has four sections: Follows
  Windows (Use system, the one choice that moves), Standard (Light, Dark), Color themes and
  Two-color themes. A theme is written as a ground and three colours in
  `ui/editor/src/palettes.ts`, and the panes, edges, selection, buttons and the code's colours
  are worked out from those, each lightened until it holds its ratio on the lightest ground it
  lands on. `test/palettes.mjs` measures every pair of every theme with its own arithmetic
  (4.5:1 for text, 3:1 for an edge that is the control) and refuses a theme list that differs
  from the host's. The title bar and the Object Browser take the theme's ground too.
  `theme.mjs` drives each one live, the menu's chosen row and the editor's right-click menu
  included, which kept the dark surface's blue until 2026-12-05. Not themed: the loading
  screen before the page draws, which is the dark surface's.
- **Go to Definition and Find All References no longer wait out an analysis** (2026-12-06).
  Both are answered by the second engine process, the quick lane, beside hover and
  completions. They read only the seeded modules and the live text, which both processes are
  given. On the first process they queued behind a whole-module diagnostics pass, which is
  fifteen to sixteen seconds on a module at VBA's ceiling, and the host gave up after eight:
  measured on the 64,803-line `Massive`, a definition asked straight after an edit failed in
  two of six tries, and now answers in 4 to 53 ms. A lens's count asks the same question as
  background work, so a hover can go in front of a screen of them. Not changed: the
  diagnostics pass itself, whose cost is the analyzer's.
- **High contrast themes** (2026-12-05). The Theme list has a High contrast section between
  Standard and the color themes: High contrast (use system), which follows Windows' app mode
  as Use system does, High contrast light and High contrast dark. The setting's values are
  `high-contrast`, `high-contrast-light` and `high-contrast-dark`. The two themes are written
  in `palettes.ts` like the color themes, black on white and white on black, and are held
  further: text and code at 7:1 where the others hold 4.5:1, an input's edge and the focus
  ring at 4.5:1, every pane edge at 3:1, a button with a drawn edge, and quiet text dimmed to
  0.88 where the others dim to 0.7. The light one is the first color theme on the light
  surface: `data-theme` is `light`, the title bar is light, and a colour is darkened to be
  read where the dark themes lighten it. The fifteen themes before it come to the same
  colours as they did, which was checked value by value. Reading the whole workspace under a
  color theme for the first time showed the brand, the version and a tree row's kind dimmed
  below 4.5:1 on the dark color themes, and the Changes pane's accepted line at 4.4:1 on
  Royal Blue; a color theme now takes the light surface's floor for dimmed text. Covered by
  `test/palettes.mjs` (17 themes, 2,132 pairs) and `theme.mjs`.
- **Code snippets** (#256, 2026-12-05). A developer gives a keyword to a block of code, and
  typing the keyword offers it in the completion list; accepting it puts the code in,
  indented where it was typed. The code uses the editor's snippet notation: `$1` and `$2`
  are places Tab moves to, `${1:name}` one with text in it, `$0` where the cursor ends.
  The list is edited under the gear, in Code snippets, and saved as each change makes a
  snippet that can be saved. Nothing ships in it. It is kept per user in `ui-state.json`,
  so it is one list for every Office application, and Restore default pane layout leaves
  it alone. A snippet is not offered in a comment, in a string, after a dot or a bang, or
  on the Immediate window's entry line. It leads the list only where a statement starts
  (a line's first word, after a `:`, after `Then` or `Else`); elsewhere it sorts with the
  keywords and is not offered until a letter is typed. Known limit: two Office applications open at once
  each hold the list they started with, so a snippet added in one is missing from the
  other until it restarts, and the last to save wins. Covered by
  `ui/editor/test/snippets.mjs` and `tools/harness/snippets.mjs`.
- **A handler Access adds reaches the open tab** (#254, 2026-12-05). Choosing an event in a
  form's property sheet makes Access add the handler to the form's module and bring the
  editor forward. With that module already open here nothing followed: the pane was already
  the active one, so not one window event arrived and the tab kept its old text. The editor
  coming forward is now a cue of its own (a second window hook, for the foreground event): the
  open modules are compared with the host once the events settle, and when the host moved
  its caret while the developer was away the surface's caret goes there too. Proven in a
  live Access with `Module.CreateEventProc` and `DoCmd.OpenModule` standing in for the
  builder: the handler shows 155ms after the editor comes forward with the caret on its
  first line, as the native editor leaves it, and pointing at a handler that already exists
  moves the caret there with nothing written. The shim log says
  `resync: the host moved its caret to L,C in <module>; following it`.
- **A large project no longer ends analysis** (#257, 2026-12-05). The engine kept, for every
  module, the whole text of the cross-module facts that module was analysed with, and made
  them all on the first request after a seed. Each text names every procedure in the project,
  so memory and time grew with the square of the module count: 3.9 GB and an out-of-memory
  exit at 240 generated modules, which is what a reporter's Access database reached. The
  engine keeps a 16-digit digest a module now, made when the module is first asked about
  (`engine/src/factsDigest.ts`); 240 modules run inside a 500 MB heap and 600 inside the
  default one, and the first request after a seed went from 6.7s to 0.45s at 160 modules
  (`engine/test/project-size.mjs`). And an engine that dies is started again, up to three
  times in a row, with the projects seeded into the new one; "Analysis has stopped" is said
  only when those are spent. Proven by killing the engine process under a live Excel: findings
  followed the next edit 180ms later, three times, and the fourth death gave the notice.
  What is left is the analyzer's own per-module name sets, which still grow with the square.
- **Analyzer v11.2.22 + VBE Rubberduck ergonomics** (2026-12-08). Adds fallback hover and
  completion docs from `'@Description`, `'@VariableDescription`, and `'@ModuleDescription`,
  hover cards and `'@` completion (including `'@Ignore` inspection names) for Rubberduck
  annotations and XLIDE directives, distinct syntax highlighting for `'@Annotation` tokens in
  dark and light themes, a `Remove unused procedure` quick fix on `unused-procedure`, and
  Rubberduck `'@TestMethod` / `'@IgnoreTest` discovery in the VBE test runner (xlide_vscode#1780).
- **Analyzer v11.2.21** (2026-12-08). Honors Rubberduck's `'@EntryPoint`, `'@ExcelHotkey`,
  `'@DefaultMember`, and `'@Enumerator` annotations in `unused-procedure`, offers a
  `Mark '<name>' as '@EntryPoint` quick fix, treats Rubberduck member annotations as transparent
  in `'''` doc comments and `attachedCommentsStart`, and honors Rubberduck's `'@Ignore` /
  `'@IgnoreModule` for direct XLIDE equivalents without warning on unknown inspection names
  (xlide_vscode#1778, #300).
- **Analyzer v11.2.19** (2026-12-06). Every module was handed how many modules mention each
  name, which no rule read, so an edit that made a module mention a name it did not, such as a
  new call to another module's function, analysed every module again: 7.7 s on 120 test
  modules where any other body edit cost 11 ms. 11.2.19 drops it (xlide_vscode#1770), and that
  edit now costs 18 ms. `index-reuse.mjs` times it with the other edits. Fixture audit: no
  source differs from 11.2.18; the same audit from 11.2.17 still finds its control.
- **An edit that lends the other modules nothing new keeps their fingerprints** (2026-12-06).
  After a seed changed any module, every module's fingerprint was made again, each from options
  the size of the project. The analyzer now says what one module lends the others
  (`projectAnalysisOptionsLentBy`, xlide_vscode#1766); when that is unchanged for every module
  a seed changed, as for a line in a procedure body, the other modules keep their fingerprints
  and only the changed ones make theirs again. On the 240-module Access database an edit's pass
  through the engine went from 510 ms to 160 ms, and live, from the write to the findings, 0.8 s
  where it was 2.3 s on 11.2.17. An edit that changed how often a name is mentioned still
  analysed every module until 11.2.19, below. `index-reuse.mjs` holds the passes after a body edit and after an
  unchanged reseed under 1% of the first pass; making every fingerprint again is 3%.
- **Analyzer v11.2.18** (2026-12-06). An Access control whose name differs only in case from
  its TypeInfo entry is the control, not a field of the record source (xlide_vscode#1759, from
  the #275 and #276 reports). A report's drawing methods take VBA's special forms, a property
  that takes an argument is called with it, and a new Access database references no Office
  library. The analysis worker sees a removed Property Let in another module (#1761), and
  after an edit it parses only the modules that changed and keeps the other modules' answers
  when the edit lends them nothing new (#1763, #1766). `index-reuse.mjs` takes back the
  Property Let step it had left out, and compares findings in order again. The engine replaces
  one module of its kept index through the analyzer's `setVbaProjectModule` in place of its
  own copy of that setter. Fixture audit, old and new bundle side by side: 258 sources, only
  the control differs.
- **Analyzer v11.2.17** (2026-12-06), shipped in 1.0.3. An Access control goes into `As
  Control` (#275), a procedure header written in each `#If` arm is declared whichever arm is
  live (#277), `n = F#(1, 2)` is a call and a mismatched type character is reported as the VBE
  reports it (#279), and `c.Controls(0).Caption` on an Access Control is late bound (#276).
- **Analyzer v11.2.16** (2026-12-05). Hovering a procedure shows each parameter as its
  declaration wrote it: `ByVal` and `ByRef`, `Optional` with its default, `ParamArray` and
  the `()` of an array (#261). A field read with `!` beside an operator, as in
  `"x" & rst!Field1`, is judged as the field and no longer as the object before the `!`
  (#258). The analysis worker keeps the options of the last 16 modules a seed analyzed.
- **Analyzer v11.2.15** (2026-12-05), shipped in 1.0.1. An Access module knows the names
  Access gives it: Application's 156 members by their bare names (`DLookup`, `Nz`,
  `CurrentDb`), and the constants of the library's Constants and OldConstants modules
  (`acDataErrContinue`, `A_FORM`). In every host a bare method of the application written
  without parentheses has its arguments counted. Across 176 fixture sources no finding
  arrived or went.
- **Analyzer v11.2.14** (2026-12-04). An expression with a part missing is reported wherever
  the VBE refuses it: `n = 1 +`, `If n > Then`, `n = Abs(1 +)`, `For i = 1 + To 3`. That is
  the gap found here while choosing the dry run's test marker (xlide_vscode#1732). No longer
  reported, as the VBE compiles them: `If n = 1 GoTo Done`, `Go To Done`, `Case = 3`.
  Compared in a real VBE for one line of each half. Across 176 fixture sources the only new
  finding is in the test runner's module that is meant not to compile.
- **Loaded again after being unloaded, the add-in comes back** (2026-12-03, #209). Clearing
  Loaded in the Add-In Manager and ticking it again connected the add-in and showed
  nothing. The host calls OnStartupComplete only for an add-in connected during its own
  startup, and the engine, the panes and the surface all came up from that call. A
  connection in any other mode now brings the session up itself.
  `tools/harness/addin-reconnect.mjs`.
- **A referenced VBA project's Public names are defined** (2026-12-03, #207). A workbook
  that references an .xlam, or a Word document and its template, compiles the Public
  variables, constants and procedures of the other project's standard modules, and every
  one was reported `Variable not defined`: a project reference has no GUID and no type
  library, so it was skipped. The host now says which references are projects and which
  open file each one is, and the engine builds what the analyzer needs from that project's
  own seed. A project that is referenced and not open has its names left alone. A class of
  the referenced project is hidden only when the saved file vouches for
  `VB_Exposed = False`. A pass analyses a referenced project before the ones that
  reference it, and a project's findings are redone when a project it references is seeded
  again, so a function added to the library clears the error in the workbook that calls
  it. Completion and hover do not offer the referenced project's names yet.
  `engine/test/referenced-projects.mjs`, `tools/harness/referenced-projects.mjs`.
- **A quick fix is tried before it is offered** (2026-12-03, #187). An audit compiled every
  quick fix in the VBE and found four kinds, all the analyzer's, that leave code the VBE
  refuses (xlide_vscode#1722 to #1725). The lightbulb already asked each refactoring's planner
  before offering it; quick fixes now get the same. The engine applies a fix to a copy of the
  text, analyses the copy for errors, and withholds a fix that would leave an error the module
  does not have, with the error named (`fixDryRun.ts`, `Dispatcher.withDryRuns`). The copy is
  analysed under its own document, which is kept so the next dry run is incremental.
  - Withheld today: nothing known. The fixes the audit found broken were repaired in the
    analyzer and taken here with v11.2.13 (2026-12-03): parentheses around a line
    continuation, `End Sub`, `End Type` and `End Enum` with code after the block, an object's
    initializer split, and `Set` on a one-line `If` or a numbered line. The dry run stays, for
    the next fix that is wrong.
  - Its tests make their own failure now that there is none to borrow: a module carrying the
    comment `' xlide-test: spoil the dry run` has it turned into a statement with an unclosed
    parenthesis in each tried copy (`Dispatcher.SpoilMarker`). The fix offered is untouched.
  - Offered on purpose: Add Option Explicit, whose point is the errors it surfaces, and the
    placeholder for a missing argument, which is undeclared until it is replaced.
  - Not tried: a module over 120,000 characters, about five thousand lines. The engine
    answers one request at a time and a dry run there is time completion waits.

- **Vim mode** (2026-11-28, #173, requested by u/CptBadAss2016 on Reddit). Vim's modes and keys
  in the code editors, behind `editor.vimMode`, off by default. The keymap is monaco-vim 0.4.4
  (MIT; CodeMirror's Vim emulation over an adapter), bundled against the page's own Monaco; what
  is this product's is in `vimmode.ts` and `vimkeys.ts`. Group editors only: the Immediate line,
  a designer's markup and a past version's tab keep the plain keys. The mode, a half-typed
  command, the `/` and `:` lines and Vim's messages are in the status bar.
  - Keys. Plain and shifted keys and Escape are Vim's. A Ctrl chord stays the editor's, except
    Ctrl+[ (Escape) and, outside insert mode, Ctrl+Q (block selection), Ctrl+D and Ctrl+U (half
    a page). The keys the host's hook takes never reach the page, so Ctrl+R is still the Project
    Explorer and redo is `:redo` or Ctrl+Shift+Z. A character typed with AltGr is given to Vim as
    the character.
  - Commands. `:w` is the host's Save, `:q` closes the tab through its own gate, `:wq` and `:x`
    do both. `u` is the surface's Undo, one editor step a press, so a rename is still undone
    across modules.
  - `.` repeats what was typed. The closer Smart Enter writes and the respelling of a line are
    kept from the keymap's record of the insert, or a repeat types the line and its correction.
  - Not done: yank and put use Vim's registers, not the Windows clipboard (Ctrl+C and Ctrl+V
    do); no vimrc or user mappings beyond `:map` for the session.
  - Read through `ui.vim`; `vim.mjs` presses real keys (page-keys.mjs) and holds the project's
    module to the page through a Vim edit and its undo; `vimkeys.mjs` pins the key policy.
    [vim-mode.md](vim-mode.md).

- **Editor zoom** (2026-12-03, #184 and #201, reported by u/keith-kld on Reddit). The code text
  was fixed at 13 pixels. `editor.zoom` sets it as a percentage, 50 through 300, for the code
  editors, a past version's tab and the designer's markup, and open editors follow a change
  at once. Ctrl+wheel over the code, Ctrl+= and Ctrl+- step it by 10, Ctrl+0 returns to 100,
  and the status bar's right end shows it with a minus and a plus; clicking the figure lists
  the levels. "Editor zoom" in Settings is the same value. `editor.fontSize`, the pixel count
  #184 added, was never released and is no longer read.
- **Interface text size** (2026-12-03, #202). `ui.fontSize`, 9 through 20 pixels with 12 the
  default, sizes the text everywhere that is not the code: the Project Explorer, the panes,
  the menus, the tabs, the status bar, every dialog and the Object Browser. "Interface text
  size" in Settings.
  - The stylesheet is fixed pixel values with no root to scale from, so the host applies the
    size as the browser's own zoom factor on both pages. Rows, icons and spacing scale with
    the text, and pointer coordinates stay the browser's.
  - The code text and a form on the designer's canvas are divided by the same factor, so the
    code keeps the size its zoom gives it and a form at 100% is the size it will run at.
  - The person's own Ctrl+wheel page zoom stays off (`IsZoomControlEnabled`); over the code
    that gesture is the editor's zoom.
  - A larger size leaves fewer pixels for everything: at 20 a window has six tenths of its
    width to lay out in. The toolbar, the tab strips and the pane tabs already fold into
    their chevrons, which is what they do there.

- **Properties follows the project of what was selected** (2026-12-04). With two workbooks
  open that each hold a component of one name, the pane was aimed by the bare name and read
  whichever project the editor was showing: selecting the second workbook's `Sheet1` showed
  the first's values, and an edit landed on the first. The selection now carries its
  project from the Explorer, a designer tab and a shown module, and the pane and its edits
  keep to it. `tools\harness\twin-properties.mjs` fails two of its three checks on the old
  host.

- **Two settings changed in quick succession are both kept** (2026-12-04). Every control posted
  the whole settings object built from the host's last echo, so a second change made before
  the first echo carried the first one's old value and took it back: two boxes ticked in the
  Settings dialog left one ticked. A change now posts its one field, which the host already
  lays over what it holds. `settings-bite.mjs` failed on the old page.
- **The Panes menu and Find, from the same read** (2026-12-04). Both failed on the old page:
  - Panes menu: closing it by its own toolbar button took the menu away and left its two
    document listeners, so the next Escape anywhere was swallowed. Ticking a row redrew the
    list and dropped the focus out of the menu. The button now closes through the menu's own
    dismiss, a ticked row keeps the focus, and Escape hands it back to the button.
  - Find and Replace stayed up over a designer or history tab and searched the editor that
    tab leaves underneath, so Replace All could rewrite a module nobody was looking at. It
    stands down while such a tab is the active one and comes back with the code.
- `pane-keys.mjs` now measures two of the 2026-12-04 pane fixes that had only been read: twelve
  Properties renders left 396 scroll listeners on the list (none now), and a project search's
  answer arriving after the scope moved to All Projects drew its 64 rows there (none now).
- **The toolbar is 23 buttons, down from 40** (2026-12-04). Five more sets of commands are rows
  under one face each, the way the bookmarks were: find, replace, go to line and the command
  palette; comment, indent and format; fold and unfold; the four commands that only exist while
  stopped; settings, the analyzer rules, restore pane layout, updates, About and Support. A row
  shows its key. The face of the stopped set is greyed outside a break, as its buttons were, and
  `act toolbar` on one of its commands answers `did: false` with the reason. What kept a button:
  save, undo, redo, compile, run, break, reset, design mode, the three steps, the breakpoint
  pair, the Object Browser, sync, the agent and Panes. The strip spans 708px, so it no longer
  slides at an ordinary window width. `menu-bar.mjs` reads the strip and each face's rows,
  `debugger-features.mjs` presses a stopped row at a real break.
  - The row under the pointer or the arrow keys is highlighted in the menu selection colour
    (2026-12-04). It was painted by `:focus`, which matches nothing while the keyboard is in the
    host, so a row hovered from there looked like every other. It is marked by class, as the
    menu bar's and the context menu's rows are.
  - A pointer crossing a group's rows takes no focus (2026-12-04). It focused the row it
    crossed, which took the keyboard out of the editor, and the rows then stayed open after the
    pointer had gone, because an open group stays while the focus is in it. The pointer marks a
    row; a press on one leaves the focus where it was; a row run from the keyboard hands the
    focus back to the face. A row no longer carries a tooltip repeating its caption and key,
    which opened over the row beneath.
  - The stopped set's rows close when the break ends (2026-12-04). Opened at a break, they
    stayed under the greyed face after the run was over, each one a press into silence.
- **A dialog opened with `keep=1` is not claimed by the request before it** (2026-12-04). Every
  api request leaves a watch that owns what appears for the next two seconds. On a slow hosted
  runner the watch of the previous request saw a References dialog first, claimed it as raised,
  and the next sweep cancelled it (the Excel 32-bit job of #229, once). While a keep was asked in
  the last four seconds, a watch that was not asked to keep claims nothing, and keeping takes a
  window out of the raised set. Not reproduced on this machine: twelve rounds at gaps up to
  2.7s kept the dialog before the change and after. The cost is that a dialog another request
  raises by accident inside those four seconds stands until the next request's watch sees it.
- **The rest of the pane read: what a redraw takes, and what was reachable only by pointer**
  (2026-12-04, #227). Each failed on the old page first.
  - Source Control rebuilt its list on every status and dropped the keyboard focus and any
    remote URL or identity typed and not yet saved. Both are carried across by what the control
    is. A change's row is in the tab order and Enter opens its comparison.
  - Tests and Locals lost the focus the same way: Run pressed by key, or a row expanded by key,
    left it on the page. It goes back to the same control of the same test or row.
  - The Tests tag filter's Clear takes itself away, and the focus it held went to the page, where
    Escape closed nothing. The focus goes to the first row, and Escape is heard on the button too.
  - The Problems right-click menu asks the host for the row's fixes first. A press or a key in
    that time now cancels it; it used to open at the old point regardless.
  - Bookmarks went on listing the marks of a module removed or renamed, or of a file that closed,
    under no project, and a row went to whichever open project had a module of that name. Held
    marks are let go when their module is no longer there. A closed tab still keeps its marks.
  - Not changed: the References list groups by module name alone, but its lookup answers inside
    one project, so two files' modules cannot meet in one list.
- **Messages a person reads are in plain words** (2026-12-04). About seventy strings in the
  host and the page were written for the code and shown to the user: "no folder was given and
  this project remembers none", "the document would not take the removal", "restored away",
  "the surface is not up yet". Each now says what happened and, where it is obvious, what to do
  ("Choose a folder first. This project has no saved folder."), starts with a capital and ends
  with a full stop. Two places still said the wrench menu; Check for updates is under Settings
  on the toolbar. The one phrase the harness matches, "did not answer in time", is kept.

- **Hover and completions no longer wait behind a diagnostics pass** (#219, 2026-12-04). The
  engine answers one request at a time, and a pass over a large module is seconds: a hover asked
  for after an edit to a 255,000-character module waited up to 2,351 ms for an answer that costs
  15, and the page's two seconds ran out first, so the tooltip showed nothing. There are now two
  engine processes. Completion, hover, signature help, re-casing, Enter and the loop iterator go
  to the second, which is sent every seed, close and edit the first is, in the same order, and
  never runs a pass. Measured on PerfFixture.xlsm, 105 hovers asked every 150 ms across three
  edits to the Huge module: worst wait 6 ms, every one answered. At open, a hover in Small
  answered in 17 ms while the first analysis was still running; it used to fail for eleven
  seconds.
  - The cost is the second process: 80 MB beside the first's 112 MB on DebugFixture, 550 MB
    beside 1,800 MB on PerfFixture, whose largest module is 1.5 MB. It skips the analysis
    worker's seed, which none of its answers read (624 MB to 550 MB, 350 ms to 273 ms a seed).
  - A lane that misses a change, or whose process dies, is retired for the session and says so
    once in the log. Everything then goes down the one lane, as before.
  - Quick fixes and the refactoring verdicts stay on the first lane: they read the last
    diagnostics answer. Definition and references were never in front of a pass and stay too.
  - `engine/test/quick-lane.mjs` holds two engines to the same answers; `text-mirror.mjs`
    checks both hold the same text.

- **Work done on every caret move and every test result** (2026-12-04). Measured before and
  after:
  - Code bar: the Procedure list was filtered, sorted and replaced entry for entry on every
    caret move, 5.2ms a move on a module of 600 procedures, so on every arrow key and every
    character typed. It is refilled when a scan or an objects answer changes what it lists,
    and a move only selects: 1.0ms, most of it the move itself.
  - Tests: the host sends the whole picture for every result that lands and each one rebuilt
    every row, so a run of 500 tests was 500 rebuilds of 500 rows (1.2s of the page's thread).
    A running picture is drawn at most once in 60ms, the first at once and the last always;
    a picture that says the run is over is drawn as it comes.
- **A dismissed menu leaves the focus where it was** (2026-12-04). A menu opens without
  taking the focus, and Escape sent it to the code editor whatever had it: the Immediate
  line, a Properties field. Dismissed with nothing chosen, the focus stays; the editor
  still gets it after a command. Failed on the old page.
- **The Tab Order list follows its selection** (2026-12-04). On a form with more controls
  than the list shows, arrowing or moving a row past the fold left it out of sight: the list
  never scrolled. The selected row is kept in view. Failed on the old page.

## What is not done

- **Not signed, and not going to be** (the owner, 2026-11-25). The installer carries no code
  signature, so Windows warns before a downloaded one is run. Self-update stands without it
  (decision 19): the editor asks GitHub for the newest release once per session, downloads the
  installer from the repository's own release, verifies it by length and the SHA-256 GitHub
  published for the asset, and starts it; the installer installs when the Office host closes.
  One brain with the api's `update` route; `update.mjs` drives it end to end against a loopback
  feed of its own.
- **Five refactorings**, three of them landed on 2026-09-03.

  - `rename` and `renameModule`, the two this product started with.
  - **Extract Method**: selected statements lifted into a Private procedure below the one they
    came from, its signature worked out from the analyzer's reference kinds and its refusals
    covering every way the meaning could move. [extract-method.md](extract-method.md) is the
    design and what shipped against it.
  - **Implement Interface**: the `IFace_Member` stub for every member a class promised with
    `Implements` and has not written, each signature copied from the interface's own source text
    rather than rebuilt, each body raising rather than silently doing nothing.
  - **Encapsulate Field**: a public module variable becomes a private one behind a property pair
    that keeps its name, so nothing that used it is rewritten - a `Property Let` for a value, a
    `Property Set` for what VBA assigns with one.
  - **Extract Variable**: a selected expression declared and assigned above the statement it came
    from. The declared type and whether the assignment needs `Set` are the analyzer's answers
    (`resolveExpressionType`, filed as xlide_vscode#61 and landed in 6.1.0), because VBA has no
    assignment form that works for both an object and a value.

  - **Inline Variable**: the pair to the one above - a local replaced by what it was assigned,
    its declaration and assignment taken away. Only an ATOMIC value, because VBA's brackets are
    an evaluation rather than grouping: `Foo (x)` passes by value where `Foo x` passes by
    reference, so parenthesising for precedence would change how every call site binds.

  - **Move to Module**: a procedure taken out of one standard module and put into another, with
    every qualified call site repointed and unqualified ones left alone, because VBA resolves
    those across the project. It refuses a procedure that touches anything Private to the module
    it would leave, naming what would be stranded.

  - **Introduce Parameter**: a local becomes a `ByVal` parameter and every call site is given the
    value it used to be assigned. It refuses when that value names anything a caller cannot see -
    a local, a parameter, or something Private to the module - because the expression reads
    perfectly where it was written and means nothing where it would have to be written instead.

  That is the set. What is left in this area is not more refactorings but the ones that need a
  capability nothing has yet: a rename that follows a symbol into a form's designer, and anything
  that has to reason about what a call does rather than what it names.

  The lightbulb offers each of them only where its planner would carry it out: every entry is
  asked of the engine before it is shown (`textDocument/refactorings`), and the right-click menu
  is where a refusal is answered in words ([lessons.md](lessons.md) finding 82).
- **A project's own conditional compilation arguments are read and honoured.** They live in the
  VBE's Project Properties box, which the object model has no property for, so they come out of
  the saved package's `dir` stream (MS-OVBA record `0x000C`) and ride the project seed. Without
  them every `#If MY_FLAG` is undecidable: both arms analysed, declarations from dead code in the
  table, and findings reportable from an arm the compiler never sees. An Access database is not
  such a package, so there they are read from the host's `Conditional Compilation Arguments`
  option, for the open database's project only (#277, 2026-12-06). Until then every Access
  project was seeded with none. Proven in a live Access: the option reads back what the project
  holds, VBA compiles the arm it names, and a seed taken after setting it carries it (the shim
  log says `seed: conditional arguments for <path>: [...]`).
- **The UserForm designer's milestones M1 to M6 have all landed**, so it is no longer a remaining
  milestone; [userform-designer.md](userform-designer.md) stays the ground truth for what it does
  and what it deliberately does not.
- **The debugger** is no longer a milestone either. v0.10.0 closed the cluster where a run that
  never happened looked like one - design mode, the current-statement marker, breakpoint state,
  the Tests pane, and the commands that grey.
- **The native pane's rendering is unobserved.** Parity compares text, so a pane that draws wrong
  while holding the right text passes every check there is.

## How it is checked

`tools\verify.ps1` is the whole local gate in one command, in three tiers. Bare, it is
21 headless steps in about a minute: vendored spec, engine currency against the analyzer checkout, the
variant-as-object guard, page and engine typecheck, build and tests, the engine language matrix
and its host-supplied facts, knowledge routes, inline comment features, the engine's own whole
test list, the seven refactoring planners with the lightbulb's verdicts over them, generated
module casing,
the headless page probes, the xlide api's route audit, the Release build, the unit tests, the
check that Release ships the api shut, and the native publish. `-Live` adds four steps that need
an open editor; `-Deep` adds four more and is the pre-release tier, the one to run before a
release rather than before a commit. All 29 take about ten minutes, the Word and Access
groups included.

**The engine's list is run whole, not by name.** The steps around it name particular suites,
which reads well and rots quietly: when the analyzer's dead-code rules arrived, three engine
suites this gate named nowhere went red and every step stayed green. `npm test` in `engine` is
the engine's own list, so a suite added there is covered here without anyone remembering to
come back.

**The live tier is not all Excel any more.** Its first group opens an Access database
(`tools\New-AccessFixture.ps1`) and runs `access.mjs` against it, because for a year every suite
ran in Excel and the places this product asks which host it is in were only ever answered one
way - which is how the test runner came to have never once run a test in Access
([lessons.md](lessons.md) finding 72). Its second opens a Word document
(`tools\New-WordFixture.ps1`) and runs `word.mjs`, which is where Word turned out to rename its
project after every save (finding 81). Both close the session they opened, so the Excel groups
after them find only Excel.

Counts move, so they are given as of this line rather than as standing facts: 664 unit tests,
69 api routes of which 67 are driven by one of the 78 suites the gate runs, 2 left out on
purpose, and 134 analyzer rules in the bundled engine.

`tools\page.ps1` is the page loop: typecheck, build, deploy into the running shim, reload, and
prove the running build is the one just made, in about a second and with no restart.
`tools\harness\xlide-api.mjs` drives a live session from a command line or a script, and
[driving-excel.md](driving-excel.md) is how.
