# xlide

A modern code editor for Microsoft Office: VBA, Power Query M, Excel names and LAMBDA formulas,
Python in Excel, ribbon XML and Office Scripts, in one window built on Monaco, the editor behind VS Code. A
local code library keeps any of them outside the workbooks.

xlide runs as its own program, `xlide.exe`, beside Excel, Word, PowerPoint or Access. The Visual
Basic Editor stays exactly as Office ships it. A small add-in inside Office does the work on the
host's own thread (reading and writing code, compiling, running, stepping), and xlide.exe talks to
it over a named pipe. Your files stay where they are, and your macros run the way they always did.

xlide is a fork of [xlide_vbide](https://github.com/WilliamSmithEdward/xlide_vbide) by William
Smith Edward, which draws the same editor over the VBE's own frame. That mode is still available:
set `editor.window` to `"vbe"`.

## What it edits

| Face | Where it lives | Applied by |
| --- | --- | --- |
| VBA modules, classes and UserForms | The workbook's VBA project | Ctrl+S, as in the VBE |
| Power Query M | The workbook's queries | Ctrl+S |
| Names and LAMBDA formulas | The workbook's Name Manager | Ctrl+S applies each draft, then saves |
| Python in Excel | `=PY(...)` cells | Ctrl+S writes each cell; Excel runs it |
| Ribbon XML | `customUI14.xml` and `customUI.xml` inside the workbook's file | Ctrl+S saves, closes and reopens the workbook |
| DAX measures | The workbook's Data Model | Ctrl+S applies each measure, then saves |
| DAX queries | `%LOCALAPPDATA%\xlide\ui-state.json`, by workbook | F5 runs them; nothing to apply |
| MDX named sets | The workbook's Data Model PivotTables | Ctrl+S applies each set, then saves |
| MDX queries | `%LOCALAPPDATA%\xlide\ui-state.json`, by workbook | F5 runs them; nothing to apply |
| Office Scripts | `.osts` files in OneDrive's `Documents\Office Scripts`, and folders you add | Ctrl+S writes the file |
| Code library | `%LOCALAPPDATA%\xlide\library.db` (SQLite) | Ctrl+S keeps it there |

The Explorer shows each open workbook with its modules, queries, and its **Names**, **Python**,
**Ribbon**, **Data Model** and **MDX** folders, then **Office Scripts** and the **Library**. Every item opens in its own tab,
and an item with unapplied changes is marked until you save or discard it. Workbooks you open or close in Excel come and go
within a second.

### Opening xlide

The **xlide** button on Excel's Developer tab, beside Visual Basic, opens xlide for that Excel. The
Visual Basic Editor does not need to be opened first: when VBA project access is trusted it comes
up without a window, and otherwise it opens and closes again on its own. Opening the VBE with
Alt+F11 still starts xlide too.

### Office Scripts

- Scripts are the `.osts` files that Excel keeps in OneDrive (`Documents\Office Scripts`), so the
  OneDrive folder must be on this PC. xlide changes only the code in a file and keeps everything
  else in it.
- **Add Folder...** (right-click Office Scripts) lists the `.osts` files of any other folder too: a
  OneDrive folder of your own, or copies on a local disk. With more than one folder, each is a
  group of its own; right-click one for **New Office Script Here...** or **Remove Folder**, which
  only stops listing it. The folders are kept in `settings.json` as `officeScripts.folders`.
  Excel runs only scripts in OneDrive or SharePoint, so a script edited in a local folder has to
  get there before Excel sees the change.
- A script button in a workbook, or a script shared with it, holds a link to the `.osts` file in
  its owner's OneDrive, not the code. To edit it here, sync that OneDrive folder to this PC and add
  it.
- A file that changed on disk since it was opened is not overwritten: discard your changes to load
  the newer version, then save again.
- **Delete** moves the file to the Recycle Bin.

### Code library

- **Save to Library...** is on every editor tab's menu, and on names, queries, Python cells and
  Office Scripts in the Explorer. Saving under a name the library already has keeps the old text
  as a version, and **Restore Previous Version** brings it back (the last 50 are kept).
- **Insert into...** puts an item to use: a VBA item becomes a module or class module, a name is
  defined in a workbook, a query is added, a Python item starts a new cell, and an Office Script
  item makes a new script.

### Python in Excel

- The Python folder lists every `=PY(...)` cell in the order Excel runs them: sheets left to
  right, then rows, then columns. Each row shows what the cell displays now, with a spinner while
  it is `#BUSY!` and an error mark for `#PYTHON!`.
- **New Python Cell** suggests the cell selected in Excel. Nothing reaches Excel until you apply.
- Right-click a cell to choose **Return Python Object** or **Return Excel Values**, **Show in
  Excel**, copy the address or code, or **Clear Cell**.
- Code is written only into an empty cell or one that already holds Python, never over data.
- One cell's formula is limited to 8,192 characters, and quotes count twice. Longer code goes in
  an earlier cell: names defined there carry over to the cells after it.
- Applying sends the code to Microsoft's cloud, which is where Python in Excel runs.

### Ribbon XML

The Ribbon folder edits a workbook's custom ribbon, the job the
[Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor) does, without closing
the workbook yourself.

- **+** adds `customUI14.xml` (Office 2010 and later, with Backstage and right-click menus) or
  `customUI.xml` (Office 2007). A new part starts from a sample tab, and **Insert Sample...** offers
  others: a group on the Home tab, every kind of control, a dynamic menu, a repurposed command,
  `startFromScratch`, the cell right-click menu and a Backstage tab.
- Completion knows which elements go where, each element's attributes and their values, and the
  part's pictures. Hovers explain elements and attributes, and show a callback's VBA signature.
- Mistakes are marked as you type: XML that is not well formed, a wrong namespace, an element in
  the wrong place, an unknown attribute or value, a duplicate or missing id, `label` together with
  `getLabel`, a picture the part does not have. **Validate** sums them up. A part with errors is not
  applied.
- **Insert Icons...** adds pictures (.png, .jpg, .gif, .bmp, .ico). Use one with `image="name"`.
  Pictures can be renamed or removed from their row's menu.
- **Generate Callbacks in RibbonCallbacks** writes an empty `Sub` with the right parameters for
  every `onAction`, `getLabel` and other callback the XML names that the project does not already
  have. **Copy Callbacks as VBA** puts them on the clipboard instead.
- Excel reads the ribbon only when it opens a file, so applying (Ctrl+S) asks first, then saves the
  workbook, closes it, writes the parts and pictures into the file and opens it again. xlide's tabs
  for it come back. All of a workbook's ribbon changes go in one apply.
- The workbook must be saved as an Open XML file (.xlsm, .xlsx, .xlam...) on this PC or in a synced
  OneDrive folder. A file that changed since it was read is not overwritten.
- If the ribbon still does not show, tick File > Options > Advanced > **Show add-in user interface
  errors** and reopen the workbook: Excel then says what it could not read.

### DAX

The Data Model folder works on a workbook's Power Pivot model, much as
[DAX Studio](https://github.com/DaxStudio/DaxStudio) does, through Excel's own connection to it.
It shows only for a workbook that has a Data Model or DAX queries.

- The folder lists the model's tables, with their row counts. Each table holds its measures and its
  columns with their data types. Hover over a table or the folder to see its relationships.
- A **measure** opens as its formula. Completion offers the engine's own functions (with their
  parameters), tables, columns, measures and variables. Hovers and signature help explain them.
  Unknown functions, tables, columns or measures, wrong argument counts and unbalanced
  parentheses are marked as you type. Ctrl+S applies the measures you changed. A formula Excel
  refuses is marked where Excel says it is wrong, and nothing else is lost.
- **Evaluate** (F5) runs a measure as you typed it, before you apply it, in a query of its own. The
  measure Excel holds stays as it was.
- **+** opens a **DAX query** tab. F5 or Ctrl+Enter runs it (or just the selected part), and the rows
  appear in the results grid under it, where you can sort, filter, profile and copy them. DMVs
  (`SELECT * FROM $SYSTEM.MDSCHEMA_MEASURES`) run too.
- **Format** lays DAX out in the DAX Formatter style. Shift+Alt+F does the same.
- Right-click a table, column or measure for ready-made queries: its rows, its distinct values, a
  row count. A measure's menu also has **Define in Query**, number formats, description, the table
  it is kept on, rename and delete. **New Measure...** starts a measure on a table. It reaches Excel
  when you apply it.
- Excel's Data Model reports query errors without a position, so the results show the engine's
  message and code. The editor's squiggles find what can be checked before running.

### MDX

The MDX folder works on the same Data Model, seen as the cube `[Model]`. Its tables are the
dimensions, and its measures are `[Measures]`. The folder shows only for a workbook that has a
Data Model or MDX queries.

- **+** opens an **MDX query** tab, started with one of the cube's measures and a hierarchy. F5 or
  Ctrl+Enter runs it (or just the selected part) into the same results grid as DAX. Each row
  level is a column, named after the level. DMVs run here too.
- Completion follows the dotted path you are typing: a dimension's hierarchies, a hierarchy's
  levels, the cube's measures, and the methods the engine has for what comes before the dot
  (`.Members`, `.Children`, `.CurrentMember`). It also offers the engine's own functions, with each
  of their forms in signature help.
- Squiggles mark a measure or hierarchy the cube does not have, a cube other than `[Model]`, and
  unbalanced brackets, parentheses and braces. An unknown function is only a warning, because
  MDX also takes some VBA functions (`Left` works, `Format` does not).
- Each **PivotTable** on the Data Model is listed with its **named sets**. Data Model PivotTables
  take no calculated members or measures (Excel refuses them; the model's measures are DAX), so
  sets are what MDX can keep in the workbook.
  - A set opens as its formula. **Evaluate** (F5) lists its members, as typed, with a measure, before
    you apply it.
  - Ctrl+S applies the sets you changed. Excel writes a set only once, so a change replaces it
    with a new set of the same name. A set on the PivotTable's rows or columns stays there.
  - When Excel refuses a set, the old one is put back, and the place Excel names is marked.
- Right-click a PivotTable for **New Set...** or to open **the MDX it runs** as a query. A set's menu has
  **Query Its Members**, dynamic or static, display folder, rename and delete.
- **Format** lays a query out with each clause and each axis on its own line.

### The editor

- Syntax highlighting, folding, multi-cursor, editor groups side by side, and search across a
  module, a project or every open project.
- With the optional language engine (built from source, not in the installer): diagnostics as
  you type, completion, hover, signature help and refactorings for VBA, from an analyzer that
  runs in its own process so a large project never stalls typing.
- Explorer, Properties, Problems, Immediate, Locals, Watch, Tests, Changes and Source Control
  panes, docked where you put them.
- Breakpoints, stepping, Run to Cursor and Set Next Statement, with Locals and Watch following
  the debugger.
- A UserForm designer, an Object Browser, a test runner, code lenses, snippets, Vim mode, light,
  dark and high-contrast themes.

## Requirements

- 64-bit Windows with Microsoft 365 (Excel, Word, PowerPoint or Access).
- The Microsoft Edge WebView2 Runtime, which Windows 11 includes.
- Python in Excel needs a Microsoft 365 plan that includes it.

## Building

There are no releases of this fork yet; build it from source.

You need:

- The .NET 10 SDK.
- The Visual Studio "Desktop development with C++" workload (Build Tools is enough), for
  ahead-of-time compilation.
- Node 20 or newer.
- Only for the optional language engine, a clone of
  [xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode) beside this one, for example
  `D:\programming\xlide_vscode`. The engine compiles its analyzer from that source.

```powershell
npm install --prefix engine
npm install --prefix ui\editor
npm run build --prefix ui\editor     # the editor page; the add-in's publish copies it, it does not rebuild it
dotnet publish xlide.slnx -c Release -r win-x64
```

The solution publish gives the add-in for both Office widths, with xlide.exe beside each:
`artifacts\publish\Xlide.Vbe.Shim\release_win-x64\` and `release_win-x86\`. The 32-bit add-in
comes with any Release publish of the add-in for x64 (`-p:XlidePublishX86=false` skips it; a Debug
publish makes only the width asked for), and publishing `src\Xlide.App` puts xlide.exe beside it.
MSBuild cannot build `Setup\Setup.vdproj`, so `dotnet` skips it with a warning.

In Visual Studio, right-click **Xlide.Vbe.Shim** > **Publish** (profile `FolderProfile`) for the
same result: both widths of the add-in, and xlide.exe beside each.

`tools\dev.ps1` does the whole loop in one command: it builds, tests, publishes, registers and
starts Excel to check that the add-in loaded.

### Registering the add-in

`tools\registry\xlide-register.reg` registers the add-in for the current user, with no
administrator rights. It holds the add-in's full path, so edit that line if your clone is not at
`D:\programming\xlide`. It registers two add-ins from the same library: the VBE's, and Excel's
COM add-in for the ribbon button. `xlide-unregister.reg` removes both. Start Excel afterwards and
press **xlide** on the Developer tab.

### Building the installer

`Setup\Setup.vdproj` is a Visual Studio Installer Project: it builds in Visual Studio, with the
Microsoft Visual Studio Installer Projects extension, not with `dotnet`. It packages the files the
Release publish above leaves in `artifacts\publish\Xlide.Vbe.Shim\`, so build the page and publish
first, then build **Setup** in Visual Studio (Release) for `Setup\Release\Setup.msi` and `setup.exe`.

The installer is the editor only: it never includes the language engine, so an installed xlide
has no VBA diagnostics, completion or refactorings. It installs per user to
`%LOCALAPPDATA%\Programs\xlide` with no administrator rights and registers both add-ins. Uninstall
it from Installed apps; settings and the code library in `%LOCALAPPDATA%\xlide` are kept.

The installer and a `.reg`/`tools\dev.ps1` registration point at different copies of the add-in,
so use one or the other.

### Checking it

```powershell
dotnet test tests\Xlide.Vbe.Core.Tests\Xlide.Vbe.Core.Tests.csproj -p:Platform=x64
npm test --prefix ui\editor
```

## Settings

Settings are kept in `%LOCALAPPDATA%\xlide\settings.json`, and most are also in the editor's
Settings dialog.

| Setting | Meaning |
| --- | --- |
| `editor.window` | `"standalone"` (default): the editor in xlide.exe, the VBE untouched. `"vbe"`: drawn over the VBE. Read when Office starts. |
| `update.checkOnStart` | Checks gabey9/xlide for new releases when the editor opens. Off by default: there are no releases yet. |
| `api.enabled` | A local API for agents to read and write modules and run tests. Off by default. |

## Repository layout

| Path | Purpose |
| --- | --- |
| `src/Xlide.App` | xlide.exe: the standalone window hosting the editor page |
| `src/Xlide.Vbe.Shim` | The native add-in loaded by Office |
| `src/Xlide.Vbe.Core` | Host-independent logic, with no COM or Win32 |
| `engine/` | The optional language engine (not in the installer) |
| `ui/editor` | The editor page |
| `Setup/` | The .msi installer (a Visual Studio Installer Project, built in Visual Studio) |
| `tools/` | Build scripts, registry files and the integration harness |
| `tests/` | Unit tests. None of them need Office |
| `docs/` | Architecture, decisions and findings. Start with [docs/standalone-window.md](docs/standalone-window.md) and [docs/architecture.md](docs/architecture.md) |

## License

[MIT](LICENSE). The original work is copyright William Smith Edward; see the license for terms.
