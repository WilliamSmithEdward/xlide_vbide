using System.Text.Json;
using Xlide.Vbe.Core.Names;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Names;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * DEFINED NAMES (Excel's Name Manager): constants, ranges, formulas and LAMBDA functions, each
 * editable in a tab of its own.
 *
 * A name lives in Workbook.Names, which the object model reads and writes in full (probed live,
 * 2026-12-20): Name.Name is "Sheet1!Total" for a sheet-level name, RefersTo is English A1 text
 * with its line breaks, and a bad definition is refused by Excel with its own message ("The
 * formula is missing an opening or closing parenthesis"), which is passed on word for word.
 *
 * The page holds the text being typed and sends it when the developer applies it (Ctrl+S, or
 * closing the tab and choosing Save): a definition half typed is not a definition Excel takes,
 * so writing on every key, the way module text is written, would only collect refusals.
 *
 * Every call here runs on the host thread: the page's messages arrive there.
 */
internal sealed partial class AddInSession
{
    /// <summary>The face a defined name's tab wears.</summary>
    private const string NameFace = "name";

    /// <summary>The face a Python in Excel cell's tab wears (AddInSession.Python.cs).</summary>
    private const string PythonFace = "py";

    /// <summary>The face a workbook's custom UI part's tab wears (AddInSession.Ribbon.cs).</summary>
    private const string RibbonFace = "rbx";

    /// <summary>The face a Data Model measure's or DAX query's tab wears (AddInSession.Dax.cs).</summary>
    private const string DaxItemFace = DaxFace;

    /// <summary>The face an MDX query's or a PivotTable set's tab wears (AddInSession.Mdx.cs).</summary>
    private const string MdxItemFace = MdxFace;

    /// <summary>The face an Office Script's tab wears (AddInSession.Scripts.cs).</summary>
    private const string ScriptFace = "osts";

    /// <summary>
    /// The project an Office Script tab belongs to. Scripts are files in OneDrive, not part of any
    /// workbook, so their tabs hang off this one id: no workbook closing takes them away.
    /// </summary>
    private const string ScriptsProjectId = "xlide:office-scripts";

    /// <summary>How the Explorer and the tabs name the scripts' project.</summary>
    private const string ScriptsDisplay = "Office Scripts";

    /// <summary>The face a code library item's tab wears (AddInSession.Library.cs).</summary>
    private const string LibraryFace = "lib";

    /// <summary>The project library tabs belong to: the library is a database, not a workbook.</summary>
    private const string LibraryProjectId = "xlide:library";

    /// <summary>How the Explorer and the tabs name the library's project.</summary>
    private const string LibraryDisplay = "Library";

    /// <summary>
    /// A tab holding one item of a workbook's that is not a module: a defined name, or a Python
    /// cell. Both are text the page edits and applies, so they share one list and one slot; the
    /// face says which a tab is, and the same full name in both ("Sheet1!A1" could be either)
    /// is two tabs.
    /// </summary>
    private readonly record struct NameTab(string FullName, string ProjectId, string Face);

    /// <summary>The name and Python tabs open, in the order they opened.</summary>
    private readonly List<NameTab> _nameTabs = [];

    /// <summary>The name or Python tab holding the active slot, if one does.</summary>
    private NameTab? _activeNameTab;

    /// <summary>True while the page holds a definition or Python code typed but not yet applied.</summary>
    private bool _namesHaveDirtyDrafts;

    private static bool IsNameFace(string? face) => string.Equals(face, NameFace, StringComparison.Ordinal);

    /// <summary>A face the shared item tabs wear: a defined name or a Python cell.</summary>
    private static bool IsItemFace(string? face) =>
        IsNameFace(face) || string.Equals(face, PythonFace, StringComparison.Ordinal)
        || string.Equals(face, RibbonFace, StringComparison.Ordinal) || string.Equals(face, DaxItemFace, StringComparison.Ordinal)
        || string.Equals(face, MdxItemFace, StringComparison.Ordinal) || IsDetachedFace(face);

    private static bool IsScriptFace(string? face) => string.Equals(face, ScriptFace, StringComparison.Ordinal);

    private static bool IsLibraryFace(string? face) => string.Equals(face, LibraryFace, StringComparison.Ordinal);

    /// <summary>
    /// A face whose tabs belong to no workbook (Office Scripts, the library): they hang off a
    /// pseudo-project of their own, which no workbook closing takes away.
    /// </summary>
    private static bool IsDetachedFace(string? face) => IsScriptFace(face) || IsLibraryFace(face);

    private static string DetachedDisplay(string face) => IsLibraryFace(face) ? LibraryDisplay : ScriptsDisplay;

    private static string DetachedProjectId(string face) => IsLibraryFace(face) ? LibraryProjectId : ScriptsProjectId;

    /// <summary>How the window title and logs mark an item tab.</summary>
    private static string ItemTabSuffix(string face) =>
        IsNameFace(face) ? "[Name]" : IsScriptFace(face) ? "[Office Script]" : IsLibraryFace(face) ? "[Library]"
        : string.Equals(face, RibbonFace, StringComparison.Ordinal) ? "[Ribbon XML]"
        : string.Equals(face, DaxItemFace, StringComparison.Ordinal) ? "[DAX]"
        : string.Equals(face, MdxItemFace, StringComparison.Ordinal) ? "[MDX]" : "[Python]";

    /// <summary>The project an item tab is shown under: its workbook, Office Scripts or the Library.</summary>
    private string? ItemTabDisplay(NameTab tab) =>
        IsDetachedFace(tab.Face) ? DetachedDisplay(tab.Face) : DisplayFromProjectId(tab.ProjectId);

    /// <summary>The project id the page means by a display, for a tab of this face.</summary>
    private string? ItemProjectId(string? projectDisplay, string face) =>
        IsDetachedFace(face) ? DetachedProjectId(face) : ProjectIdFromDisplay(projectDisplay);

    private static bool SameNameTab(NameTab tab, string fullName, string projectId, string face) =>
        string.Equals(tab.Face, face, StringComparison.Ordinal)
        && string.Equals(tab.FullName, fullName, StringComparison.OrdinalIgnoreCase)
        && string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase);

    private void OpenOrActivateNameTab(string fullName, string projectId, string face = NameFace, bool publish = true)
    {
        var index = _nameTabs.FindIndex(tab => SameNameTab(tab, fullName, projectId, face));
        if (index < 0)
        {
            _nameTabs.Add(new NameTab(fullName, projectId, face));
            index = _nameTabs.Count - 1;
        }

        // As for a Power Query tab: the native module shown now is not a fresh native move.
        _lastNativeActive = (_editorSurface?.Module, _shownProject);
        _activeDesignerTab = null;
        _activeHistoryTab = null;
        _activePqTab = null;
        _activeNameTab = _nameTabs[index];
        if (publish)
        {
            PublishModules();
        }

        if (_frameVisible)
        {
            _editorSurface?.Focus();
        }
    }

    /// <summary>The page clicked a name's or Python cell's tab: it takes the active slot if it is open.</summary>
    private void ActivateNameTab(string fullName, string? projectDisplay, string face)
    {
        var projectId = ItemProjectId(projectDisplay, face) ?? _shownProject;
        if (string.IsNullOrEmpty(projectId))
        {
            return;
        }

        var index = _nameTabs.FindIndex(tab => SameNameTab(tab, fullName, projectId, face));
        if (index < 0)
        {
            Log.Info($"names: no {ItemTabSuffix(face)} tab open for {fullName}");
            return;
        }

        OpenOrActivateNameTab(_nameTabs[index].FullName, projectId, face);
    }

    private bool CloseNameTab(string fullName, string? projectDisplay, string face, bool publish = true)
    {
        string? projectId = null;
        if (!string.IsNullOrWhiteSpace(projectDisplay) || IsDetachedFace(face))
        {
            projectId = ItemProjectId(projectDisplay, face);
            if (projectId is null)
            {
                // A project that matches nothing must never close another workbook's tab.
                return false;
            }
        }

        bool Matches(NameTab tab) =>
            string.Equals(tab.Face, face, StringComparison.Ordinal)
            && string.Equals(tab.FullName, fullName, StringComparison.OrdinalIgnoreCase)
            && (projectId is null || string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase));

        var removed = _nameTabs.RemoveAll(Matches);
        if (_activeNameTab is { } shown && Matches(shown))
        {
            _activeNameTab = null;
        }

        if (removed > 0 && publish)
        {
            PublishModules();
        }

        return removed > 0;
    }

    private void RenameNameTab(string oldFullName, string newFullName, string projectId, string face = NameFace)
    {
        var changed = false;
        for (var i = 0; i < _nameTabs.Count; i++)
        {
            if (SameNameTab(_nameTabs[i], oldFullName, projectId, face))
            {
                _nameTabs[i] = _nameTabs[i] with { FullName = newFullName };
                changed = true;
            }
        }

        if (_activeNameTab is { } shown && SameNameTab(shown, oldFullName, projectId, face))
        {
            _activeNameTab = shown with { FullName = newFullName };
            changed = true;
        }

        if (changed)
        {
            PublishModules();
        }
    }

    /// <summary>A request from the page's Names editor, answered under the same id.</summary>
    private void OnNamesRequested(int requestId, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("action", out var actionRaw);
        var action = string.IsNullOrWhiteSpace(actionRaw) ? "list" : actionRaw.Trim();

        // Add Folder... with no folder named raises the system's folder chooser, which is modal:
        // deferred off WebView2's WebMessageReceived callback, as the sync dialog's is, to keep
        // its message loop from re-entering the page's.
        if (string.Equals(action, ScriptsActionPrefix + "addFolder", StringComparison.OrdinalIgnoreCase)
            && (!args.TryGetValue("folder", out var named) || string.IsNullOrWhiteSpace(named))
            && _editorSurface is { } surface)
        {
            surface.RunOnHostThread(() =>
            {
                string chosen;
                try
                {
                    chosen = ChooseScriptFolder();
                }
                catch (Exception ex)
                {
                    Log.Error("scripts: Add Folder failed", ex);
                    chosen = NamesMutation(false, action, null, null, null, null, ex.Message, null);
                }

                _editorSurface?.SendNamesResult(requestId, chosen);
            });
            return;
        }

        string json;
        try
        {
            json = HandleNamesOnHost(action, args, body);
        }
        catch (Exception ex)
        {
            Log.Error($"names: '{action}' failed on host: {ex.Message}");
            json = NamesMutation(false, action, null, null, null, null, ex.Message, null);
        }

        _editorSurface?.SendNamesResult(requestId, json);
    }

    private string HandleNamesOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var project);
        args.TryGetValue("name", out var name);

        // Python cells come over the same channel: the same tabs, the same apply-then-save.
        if (action.StartsWith(PythonActionPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return HandlePythonOnHost(action[PythonActionPrefix.Length..], args, body);
        }

        // So does a workbook's ribbon XML, which is in its file rather than its object model.
        if (action.StartsWith(RibbonActionPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return HandleRibbonOnHost(action[RibbonActionPrefix.Length..], args, body);
        }

        // And the Data Model's measures and DAX queries.
        if (action.StartsWith(DaxActionPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return HandleDaxOnHost(action[DaxActionPrefix.Length..], args, body);
        }

        // And MDX: queries against the same model, and the PivotTables' named sets.
        if (action.StartsWith(MdxActionPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return HandleMdxOnHost(action[MdxActionPrefix.Length..], args, body);
        }

        // So do Office Scripts, which are files rather than anything in a workbook.
        if (action.StartsWith(ScriptsActionPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return HandleScriptsOnHost(action[ScriptsActionPrefix.Length..], args, body);
        }

        // And the code library, which is a database.
        if (action.StartsWith(LibraryActionPrefix, StringComparison.OrdinalIgnoreCase))
        {
            return HandleLibraryOnHost(action[LibraryActionPrefix.Length..], args, body);
        }

        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return string.Equals(action, "list", StringComparison.OrdinalIgnoreCase)
                ? JsonSerializer.Serialize(new NamesListReply(true, HostApp.Name, [], null), NamesJsonContext.Default.NamesListReply)
                : NamesMutation(false, action, project, name, null, null, "Defined names belong to Excel workbooks.", null);
        }

        switch (action.ToLowerInvariant())
        {
            case "list":
                return JsonSerializer.Serialize(GatherNames(), NamesJsonContext.Default.NamesListReply);
            case "open":
                return OpenName(project, name);
            case "update":
                return UpdateName(project, name, ReadNamesBody(body));
            case "add":
                return AddName(project, ReadNamesBody(body));
            case "delete":
                return DeleteName(project, name);
            default:
                return NamesMutation(false, action, project, name, null, null, $"Unknown names action '{action}'.", null);
        }
    }

    private static NamesWriteBody ReadNamesBody(string body)
    {
        if (string.IsNullOrWhiteSpace(body))
        {
            return new NamesWriteBody(null, null, null, null);
        }

        return JsonSerializer.Deserialize(body, NamesJsonContext.Default.NamesWriteBody)
            ?? new NamesWriteBody(null, null, null, null);
    }

    private NamesListReply GatherNames()
    {
        var results = new List<NamesWorkbookReply>();
        var openBooks = SnapshotOpenWorkbooks();
        try
        {
            foreach (var projectId in GetOrderedPowerQueryProjectIds(null))
            {
                var display = DisplayFromProjectId(projectId);
                if (string.IsNullOrWhiteSpace(display) || IsProjectIgnored(projectId, display))
                {
                    continue;
                }

                // Add-ins (.xlam) are not in Workbooks, but Workbooks("x.xlam") still finds one.
                if (openBooks.TryGetValue(display, out var book))
                {
                    results.Add(ReadWorkbookNames(book, projectId, display));
                    continue;
                }

                using var addIn = FindWorkbookWithRetry(display);
                if (addIn is not null)
                {
                    results.Add(ReadWorkbookNames(addIn, projectId, display));
                }
            }
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new NamesListReply(true, HostApp.Name, [.. results], null);
    }

    private static NamesWorkbookReply ReadWorkbookNames(DispatchObject book, string projectId, string display)
    {
        var list = new List<DefinedNameReply>();
        try
        {
            using var names = book.GetObject("Names");
            if (names is null)
            {
                return new NamesWorkbookReply(projectId, display, [], null);
            }

            var count = names.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var one = names.GetItem(i);
                    if (one is null)
                    {
                        continue;
                    }

                    var fullName = one.GetString("Name");
                    if (string.IsNullOrEmpty(fullName) || WorkbookNames.IsInternal(fullName))
                    {
                        continue;
                    }

                    list.Add(Describe(one, fullName));
                }
                catch (Exception ex)
                {
                    // One unreadable name is skipped, not the workbook's whole list.
                    Log.Verbose($"names: item {i} of {display} unreadable: {ex.Message}");
                }
            }
        }
        catch (Exception ex)
        {
            return new NamesWorkbookReply(projectId, display, [.. list], $"The names of '{display}' could not be read: {ex.Message}");
        }

        return new NamesWorkbookReply(projectId, display, [.. list], null);
    }

    private static DefinedNameReply Describe(DispatchObject one, string fullName)
    {
        var (scope, bare) = WorkbookNames.SplitScope(fullName);
        var refersTo = one.GetString("RefersTo") ?? string.Empty;
        var comment = one.TryGetString("Comment", out var c) ? c ?? string.Empty : string.Empty;
        var visible = !one.TryGetBool("Visible", out var v) || v;
        var kind = WorkbookNames.Classify(refersTo).ToString().ToLowerInvariant();
        return new DefinedNameReply(fullName, bare, scope, refersTo, comment, visible, kind);
    }

    /// <summary>Finds a name by Excel's full name, walking the collection so a sheet scope always matches.</summary>
    private static DispatchObject? FindName(DispatchObject book, string fullName)
    {
        using var names = book.GetObject("Names");
        if (names is null)
        {
            return null;
        }

        var count = names.GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            var one = names.GetItem(i);
            if (one is null)
            {
                continue;
            }

            if (string.Equals(one.GetString("Name"), fullName, StringComparison.OrdinalIgnoreCase))
            {
                return one;
            }

            one.Dispose();
        }

        return null;
    }

    /// <summary>The workbook a request names, or a refusal saying why there is none.</summary>
    private (DispatchObject? Book, string? ProjectId, string? Display, string? Refusal) ResolveNamesWorkbook(string? project)
    {
        var projectId = ProjectIdFromDisplay(project) ?? ResolveProjectIdForPowerQuery(project);
        var display = DisplayFromProjectId(projectId);
        if (projectId is null || string.IsNullOrWhiteSpace(display))
        {
            return (null, null, null, $"No open workbook is called '{project}'.");
        }

        var book = FindWorkbookWithRetry(display);
        return book is null
            ? (null, projectId, display, $"Workbook '{display}' could not be reached in Excel.")
            : (book, projectId, display, null);
    }

    private string OpenName(string? project, string? fullName)
    {
        if (string.IsNullOrWhiteSpace(fullName))
        {
            return NamesMutation(false, "open", project, fullName, null, null, "Which name? None was given.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return NamesMutation(false, "open", project, fullName, null, null, refusal, null);
            }

            using var one = FindName(book, fullName);
            if (one is null)
            {
                CloseNameTab(fullName, display, NameFace);
                return NamesMutation(false, "open", display, fullName, null, null, $"'{fullName}' is no longer defined in {display}.", null);
            }

            var cased = one.GetString("Name") ?? fullName;
            OpenOrActivateNameTab(cased, projectId!);
            return NamesMutation(true, "open", display, cased, null, null, null, null);
        }
    }

    private string UpdateName(string? project, string? fullName, NamesWriteBody write)
    {
        if (string.IsNullOrWhiteSpace(fullName))
        {
            return NamesMutation(false, "update", project, fullName, null, null, "Which name? None was given.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return NamesMutation(false, "update", project, fullName, null, null, refusal, null);
            }

            using var one = FindName(book, fullName);
            if (one is null)
            {
                return NamesMutation(false, "update", display, fullName, null, null, $"'{fullName}' is no longer defined in {display}.", null);
            }

            var changed = new List<string>();
            try
            {
                if (write.RefersTo is not null)
                {
                    var definition = WorkbookNames.ForWrite(write.RefersTo);
                    if (definition is null)
                    {
                        return NamesMutation(false, "update", display, fullName, null, null, $"'{fullName}' needs a definition; an empty one is not kept.", ReadWorkbookNames(book, projectId!, display!));
                    }

                    if (!string.Equals(one.GetString("RefersTo"), definition, StringComparison.Ordinal))
                    {
                        one.SetString("RefersTo", definition);
                        changed.Add("definition");
                    }
                }

                if (write.Comment is not null
                    && !string.Equals(one.TryGetString("Comment", out var oldComment) ? oldComment : null, write.Comment, StringComparison.Ordinal))
                {
                    one.SetString("Comment", write.Comment);
                    changed.Add("comment");
                }

                string? newFullName = null;
                if (!string.IsNullOrWhiteSpace(write.NewName))
                {
                    var bare = WorkbookNames.SplitScope(write.NewName.Trim()).Name;
                    var oldBare = WorkbookNames.SplitScope(fullName).Name;
                    if (!string.Equals(oldBare, bare, StringComparison.Ordinal))
                    {
                        // Excel ignores a rename that changes only letter case, without an error
                        // (2026-12-20, 16.0.20625: Broken3 -> BROKEN3 read back Broken3). Going
                        // through a name of its own first is a real rename both times.
                        if (string.Equals(oldBare, bare, StringComparison.OrdinalIgnoreCase))
                        {
                            one.SetString("Name", "xlide_rename_" + Guid.NewGuid().ToString("N")[..12]);
                            try
                            {
                                one.SetString("Name", bare);
                            }
                            catch
                            {
                                // Never leave the name under the stand-in.
                                one.SetString("Name", oldBare);
                                throw;
                            }
                        }
                        else
                        {
                            one.SetString("Name", bare);
                        }

                        var readBack = one.GetString("Name") ?? fullName;
                        if (!string.Equals(WorkbookNames.SplitScope(readBack).Name, bare, StringComparison.Ordinal))
                        {
                            // Whatever Excel did, it is not what was asked: say what it holds
                            // rather than report a rename that did not happen.
                            Log.Info($"names: {display} {fullName} rename to {bare} not taken; Excel reads {readBack}");
                            return NamesMutation(false, "update", display, fullName, null, null, $"Excel kept the name '{readBack}' instead of '{bare}'.", ReadWorkbookNames(book, projectId!, display!));
                        }

                        newFullName = readBack;
                        changed.Add("name");
                        RenameNameTab(fullName, newFullName, projectId!);
                    }
                }

                var shown = newFullName ?? fullName;
                Log.Info($"names: {display} {shown} -> {(changed.Count == 0 ? "nothing changed" : string.Join(", ", changed))}");
                return NamesMutation(
                    true,
                    "update",
                    display,
                    fullName,
                    newFullName,
                    changed.Count == 0 ? $"'{shown}' already says that."
                        : changed is ["name"] ? $"Renamed '{fullName}' to '{newFullName}' in {display}."
                        : $"Applied '{shown}' to {display}.",
                    null,
                    ReadWorkbookNames(book, projectId!, display!));
            }
            catch (Exception ex)
            {
                // Excel's own words: it says what is wrong with the formula better than a wrapper would.
                Log.Info($"names: {display} {fullName} refused: {ex.Message}");
                return NamesMutation(false, "update", display, fullName, null, null, $"Excel did not take '{fullName}': {ex.Message}", ReadWorkbookNames(book, projectId!, display!));
            }
        }
    }

    private string AddName(string? project, NamesWriteBody write)
    {
        var asked = write.Name?.Trim();
        if (string.IsNullOrEmpty(asked))
        {
            return NamesMutation(false, "add", project, null, null, null, "A new name needs a name.", null);
        }

        var definition = WorkbookNames.ForWrite(write.RefersTo) ?? "=0";
        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return NamesMutation(false, "add", project, asked, null, null, refusal, null);
            }

            var (scope, bare) = WorkbookNames.SplitScope(asked);
            using (var existing = FindName(book, WorkbookNames.QualifiedName(scope, bare)))
            {
                if (existing is not null)
                {
                    return NamesMutation(false, "add", display, asked, null, null, $"'{asked}' is already defined in {display}.", null);
                }
            }

            try
            {
                DispatchObject? made;
                if (scope is null)
                {
                    using var names = book.GetObject("Names");
                    made = names?.CallObject("Add", bare, definition);
                }
                else
                {
                    using var sheets = book.GetObject("Worksheets");
                    using var sheet = sheets?.GetItem(scope)
                        ?? throw new InvalidOperationException($"There is no worksheet called '{scope}' in {display}.");
                    using var sheetNames = sheet.GetObject("Names");
                    made = sheetNames?.CallObject("Add", bare, definition);
                }

                using (made)
                {
                    if (made is null)
                    {
                        return NamesMutation(false, "add", display, asked, null, null, "Excel did not make the name.", null);
                    }

                    if (!string.IsNullOrEmpty(write.Comment))
                    {
                        made.SetString("Comment", write.Comment);
                    }

                    var fullName = made.GetString("Name") ?? asked;
                    Log.Info($"names: {display} {fullName} added");
                    OpenOrActivateNameTab(fullName, projectId!);
                    return NamesMutation(true, "add", display, fullName, null, $"Defined '{fullName}' in {display}.", null, ReadWorkbookNames(book, projectId!, display!));
                }
            }
            catch (Exception ex)
            {
                Log.Info($"names: {display} {asked} not added: {ex.Message}");
                return NamesMutation(false, "add", display, asked, null, null, $"Excel did not take '{asked}': {ex.Message}", null);
            }
        }
    }

    private string DeleteName(string? project, string? fullName)
    {
        if (string.IsNullOrWhiteSpace(fullName))
        {
            return NamesMutation(false, "delete", project, fullName, null, null, "Which name? None was given.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return NamesMutation(false, "delete", project, fullName, null, null, refusal, null);
            }

            using (var one = FindName(book, fullName))
            {
                if (one is null)
                {
                    CloseNameTab(fullName, display, NameFace);
                    return NamesMutation(false, "delete", display, fullName, null, null, $"'{fullName}' is no longer defined in {display}.", ReadWorkbookNames(book, projectId!, display!));
                }

                try
                {
                    one.Invoke("Delete");
                }
                catch (Exception ex)
                {
                    return NamesMutation(false, "delete", display, fullName, null, null, $"Excel did not delete '{fullName}': {ex.Message}", null);
                }
            }

            Log.Info($"names: {display} {fullName} deleted");
            CloseNameTab(fullName, display, NameFace);
            return NamesMutation(true, "delete", display, fullName, null, $"Deleted '{fullName}' from {display}.", null, ReadWorkbookNames(book, projectId!, display!));
        }
    }

    private static string NamesMutation(
        bool ok,
        string action,
        string? project,
        string? name,
        string? newName,
        string? detail,
        string? refusal,
        NamesWorkbookReply? workbook) =>
        JsonSerializer.Serialize(
            new NamesMutationReply(ok, action, project, name, newName, detail, refusal, workbook),
            NamesJsonContext.Default.NamesMutationReply);
}
