# Coming from Classic VBE to XLIDE

XLIDE runs Monaco (the editor behind VS Code) directly inside the Office Visual Basic Editor for
Excel, Word, PowerPoint, Access, Outlook, Visio, and Project. Your files and VBA projects stay
where they are, and native VBE remains underneath as the compiler and debugger, so `F5`, `F8`,
breakpoints, and Break Mode continue to work as expected.

This guide maps familiar classic VBE habits to XLIDE and introduces the modern editing features
that classic VBE never had.

## 1. Classic VBE to XLIDE Migration Map

| Classic VBE Habit | XLIDE Equivalent | Notes |
| --- | --- | --- |
| **View -> Immediate Window (`Ctrl+G`)** | Bottom **Immediate** pane (`Ctrl+G` by default), or pop out a floating Immediate window | Enable **Immediate: Free-edit mode** (`immediate.freeEditMode`) in Settings for a classic single-buffer Immediate experience. `Ctrl+G` can be rebound in **Keyboard Shortcuts** if you prefer Go to Line. |
| **Docking / arranging tool windows** | Drag any pane tab by its title to dock it on the left, right, bottom, or as a tab | A five-zone compass shows where the pane will land. Layout persists across Office restarts (`docs/user-preferences.md`). |
| **Tools -> Options...** | **Settings** dialog (gear icon) for XLIDE preferences, plus **Native VBE Options...** (`nativeVbeOptions`) | Open Native VBE Options directly from the Settings header, the gear flyout, or Keyboard Shortcuts. |
| **Temporarily return to native VBE** | Toggle native VBE from the toolbar / menu | Useful whenever you need a native VBE dialog or legacy add-in window. |
| **Hovering variables in Break Mode (Auto Data Tips)** | Hover any local variable, module-level variable, or simple member expression (e.g. `a`, `ws.Name`) while paused in Break Mode | Shows `expr = value` at the top of the hover tooltip alongside static type info. Function calls with `()` and `Sub`/`Function` declarations are never executed on hover. |
| **Insert -> Module / Class Module / UserForm** | Toolbar menu or right-click any project/module row in **Project Explorer** | New modules automatically include `Option Explicit` when `editor.insertOptionExplicit` is enabled. |
| **Startup & personal projects cluttering Project Explorer** | **Settings -> Explorer & Tabs -> Startup & personal projects in Explorer** (`explorer.personalWorkbookMode`) | Applies to all Excel `XLSTART` / alternate startup files (such as `PERSONAL.XLSB` or `personal.xlsm`), Word `STARTUP` templates / `Normal.dotm`, and MS Project `Global.mpt`. Choose `No Change`, `Pin to Bottom` (auto-collapsed), or `Hidden`. |
| **Ctrl+F / Ctrl+H Find & Replace** | Floating **Search** widget (`Ctrl+F` / `Ctrl+H` / `Ctrl+Shift+F`) | Scoped to current module, current project, or all open projects, with regex and multi-line support. Replace All is a single undo step. |
| **Tools -> References & Object Browser (`F2`)** | Themed **References** dialog and floating **Object Browser** (`F2`) | Reads directly from referenced type libraries; double-clicking your own members jumps to definition. |
| **UserForm Designer** | Built-in **UserForm Designer** (visual canvas + side-by-side markup text view) | Both views share one undo stack; the underlying form is updated when you press `Ctrl+S`. |
| **Text size in panes vs. code** | **Editor zoom** (`Ctrl+Wheel` / `editor.zoom`), **UI font size** (`ui.fontSize`), and **Tool pane font size** (`ui.toolPaneFontSize`) | Code text, general UI chrome, and bottom tool panes (Immediate, Locals, Watch, Problems, etc.) can each be sized independently. |
| **Hidden module/member attributes** | Rubberduck-compatible comment annotations (`'@PredeclaredId`, `'@Description`, `'@DefaultMember`, etc.) | See [docs/attributes.md](attributes.md). Applied automatically on save when `attributes.applyOnSave` is enabled. |

## 2. Modern VS Code / Monaco Features for VBA Developers

If you have only used the classic VBE, these built-in XLIDE capabilities can save significant time:

### Editing & Navigation
- **Quick Reference & Keyboard Shortcuts (`Alt+/`)**: Press `Alt+/` to toggle the Quick Reference tab inside Keyboard Shortcuts. Pin your most-used shortcuts to keep them at the top, or click any row to rebind it.
- **Multi-cursor editing**: Select a word and press `Ctrl+D` to select the next occurrence, `Ctrl+Shift+L` to select all occurrences, or `Ctrl+Alt+Up` / `Ctrl+Alt+Down` to place cursors on adjacent lines.
- **Split editors (`Ctrl+\`)**: View and edit two modules (or two parts of the same module) side by side. Drag any tab to an edge of an editor group to split.
- **Code folding & Minimap**: Collapse `Sub`/`Function`/`Property` blocks, `If`/`Select Case` blocks, and comment regions; scan long modules via the right-hand minimap (`editor.minimap`).
- **Auto-align `As` keywords**: Enable `format.autoAlignAsKeywords` (or run the Align `As` command) to align variable and parameter `As` clauses automatically, including on Quick Fix edits.
- **Code snippets & built-in VBA productivity snippets**: Define reusable VBA templates with tab stops, or type `errhandler`, `perfguard`, `propgetlet`, `propgetset`, `dict`, `fso`, `adodb`, or `lastrow` to insert curated VBA scaffolds from IntelliSense completion (toggleable in **Code snippets -> Include built-in VBA productivity snippets**, on by default; custom snippets with the same keyword always take precedence).
- **Procedure doc-comment generator**: Run **Generate procedure doc comment** from the editor context menu or Command Palette (`F1`) inside any `Sub`, `Function`, or `Property` to insert a structured `Summary` / `@param` / `@returns` comment block that powers XLIDE hover tooltips.
- **Bookmarks & Code Tags**: Mark lines with persistent bookmarks, or browse `TODO` / `FIXME` / custom tags in the **Tags** pane.
- **Vim mode**: Optional modal editing (`editor.vimMode`) while preserving `F5`, `F8`, and standard `Ctrl` shortcuts. See [docs/vim-mode.md](vim-mode.md).

### Analysis, Refactoring & Testing
- **Diagnostics as you type & Quick Fixes (`Ctrl+.`)**: Unused variables, missing `Option Explicit`, implicit `Variant`, and dozens of other checks appear live in the editor and **Problems** pane. Press `Ctrl+.` (or click the lightbulb) to apply fixes or turn off/suppress individual rules.
- **CodeLens**: Inline reference counts above every procedure (click to list all callers) and `Run test` / `Debug test` lenses above `@xlide-test` procedures (`editor.codeLens`).
- **Automated refactorings**: Rename Symbol (`Ctrl+Shift+R`), Extract Method, Extract Variable, Inline Variable, Encapsulate Field, Implement Interface, and Move to Module.
- **Built-in Test Runner**: Annotate test procedures with `'@xlide-test` and run or debug them from the **Tests** pane or CodeLens.
- **Project Health Audit**: Run **Workbook health audit** / **Project Health Audit** from the Settings gear menu or Command Palette (`F1`) to review project-wide health score, errors, warnings, unused code, missing `Option Explicit`, and clickable module hotspots.

### Debugging
- **Break-Mode inline variable values**: While paused or stepping (`F8`), active local variable values appear inline at the end of executed lines (toggleable via **Settings -> Inline variable values in Break Mode**, on by default), and break-mode hover tooltips include a one-click **Add a watch** link.
- **Project-wide Breakpoints pane**: Open the **Breakpoints** pane (from the toolbar Panes menu, Settings, or Keyboard Shortcuts) to view, jump to, remove, or clear all breakpoints across open modules.
- **Docked Call Stack pane**: Open the **Call Stack** pane (from the toolbar Panes menu, Settings, or Keyboard Shortcuts) to inspect active Break-Mode frames with click-to-jump. Switch between the active stopped procedure (`current`) and the full native VBE call chain (`fullChain`) directly from the pane toolbar or `debug.callStackMode` in Settings, or open the native VBE Call Stack dialog (`Ctrl+L`).

### Project Organization, Version Control & Power Query
- **Folder view (`'@Folder("Parent.Child")`)**: Switch Project Explorer between flat **Tree** view and Rubberduck-style **Folders** view, with configurable **Folder auto-collapse** (`explorer.folderAutoCollapse`: keep sibling folders open by default, collapse only on editor follow, or always collapse) and **Module auto-collapse** (`explorer.moduleAutoCollapse`: collapse on any module expansion by default, collapse only on editor follow, or keep multiple modules expanded at once).
- **Changes pane & Git Source Control**: Track every edit in rounds (with one-click diff and restore), or commit, branch, blame, fetch, pull, and push directly from the **Source Control** pane. See [docs/source-control.md](source-control.md).
- **Power Query M Editor (Excel)**: Inspect, edit, format, and view lineage/applied steps for workbook Power Query formulas directly inside XLIDE.
- **Themes & 24 UI Languages**: Choose from built-in Dark, Light, Two-color, Community, and High Contrast palettes or create custom palettes in the **Color Theme Editor**, and switch UI language across 24 offline language packs.

## 3. Known Intentional Differences

- **Native VBE is still the compiler and debugger:** VBA modules are stored by VBE in the active Windows ANSI code page; characters outside your machine's ANSI code page cannot be stored in VBE itself.
- **Read-only AI help vs. Local Agent API:** You never need to enable `api.enabled` to ask an AI assistant about XLIDE usage or settings. Use **About -> Copy context for AI help** to copy a safe, read-only summary (version, UI language, and non-default settings only, with no VBA code or host file data).
