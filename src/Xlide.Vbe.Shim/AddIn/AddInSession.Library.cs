using System.Text.Json;
using Xlide.Vbe.Core.Library;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Library;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * THE CODE LIBRARY: VBA, names, Power Query, Python and Office Scripts kept in a local SQLite
 * database (CodeLibrary in Core), apart from any workbook.
 *
 * The page saves into it ("Save to Library" on a tab or an Explorer row), lists it under its own
 * Explorer root, edits an item in a tab of its own and saves it back with Ctrl+S, and puts an item
 * to use again: a VBA item becomes a module of a workbook here, because only the host can make
 * one; the other kinds go through the editors that already make them (a name, a query, a Python
 * cell, a script), which the page drives.
 *
 * The database is opened for each request and closed after it: a request is rare and quick, and
 * nothing holds the file between them, so two Office processes share it without either waiting
 * long. The tabs are the item tabs with the "lib" face, under one pseudo-project.
 */
internal sealed partial class AddInSession
{
    private const string LibraryActionPrefix = "library.";

    private static string LibraryPath => Path.Combine(UserPreferences.Root, CodeLibrary.FileName);

    private string HandleLibraryOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("item", out var item);
        try
        {
            switch (action.ToLowerInvariant())
            {
                case "list":
                    return JsonSerializer.Serialize(new LibraryListReply(true, HostApp.Name, [ReadLibrary()], null), LibraryJsonContext.Default.LibraryListReply);
                case "open":
                    return OpenLibraryItem(item);
                case "save":
                    return SaveToLibrary(ReadLibraryBody(body));
                case "update":
                    return UpdateLibraryItem(item, ReadLibraryBody(body));
                case "rename":
                    return RenameLibraryItem(item, args.TryGetValue("newName", out var newName) ? newName : null);
                case "delete":
                    return DeleteLibraryItem(item);
                case "restore":
                    return RestoreLibraryItem(item);
                case "insertvba":
                    return InsertLibraryModule(item, args.TryGetValue("project", out var project) ? project : null,
                        args.TryGetValue("componentKind", out var kind) && kind == "2" ? 2 : 1);
                default:
                    return LibraryMutation(false, action, item, null, $"Unknown library action '{action}'.", null);
            }
        }
        catch (SqliteException ex)
        {
            Log.Error($"library: '{action}' failed", ex);
            return LibraryMutation(false, action, item, null, $"The code library ({LibraryPath}) could not be used: {ex.Message}", null);
        }
        catch (DllNotFoundException)
        {
            return LibraryMutation(false, action, item, null, "This Windows has no winsqlite3.dll, which the code library needs (Windows 10 and 11 ship it).", null);
        }
    }

    private static LibraryWriteBody ReadLibraryBody(string body) =>
        string.IsNullOrWhiteSpace(body)
            ? new LibraryWriteBody(null, null, null, null, null)
            : JsonSerializer.Deserialize(body, LibraryJsonContext.Default.LibraryWriteBody) ?? new LibraryWriteBody(null, null, null, null, null);

    private static string FullNameOf(LibraryItem item) => $"{LibraryKinds.Label(item.Kind)}/{item.Name}";

    private static LibraryItemReply ReplyOf(LibraryItem item) => new(
        FullNameOf(item), item.Id, item.Kind, item.Name, item.Content, item.Description, item.Source, item.Created, item.Modified, item.Versions);

    private static LibraryFolderReply ReadLibrary()
    {
        using var library = CodeLibrary.Open(LibraryPath);
        return new LibraryFolderReply(LibraryProjectId, LibraryDisplay, [.. library.List().Select(ReplyOf)], null, LibraryPath);
    }

    private static LibraryItem? FindLibraryItem(CodeLibrary library, string? fullName) =>
        string.IsNullOrWhiteSpace(fullName)
            ? null
            : library.List().FirstOrDefault(one => string.Equals(FullNameOf(one), fullName.Trim(), StringComparison.OrdinalIgnoreCase));

    private static string NotInLibrary(string? fullName) => $"The library has no '{fullName}' any more; the list is reloaded.";

    private string OpenLibraryItem(string? fullName)
    {
        using (var library = CodeLibrary.Open(LibraryPath))
        {
            var found = FindLibraryItem(library, fullName);
            if (found is null)
            {
                CloseNameTab(fullName ?? string.Empty, LibraryDisplay, LibraryFace);
                return LibraryMutation(false, "open", fullName, null, NotInLibrary(fullName), ReadLibrary());
            }

            fullName = FullNameOf(found);
        }

        OpenOrActivateNameTab(fullName, LibraryProjectId, LibraryFace);
        return LibraryMutation(true, "open", fullName, null, null, null);
    }

    private static string SaveToLibrary(LibraryWriteBody write)
    {
        if (write.Content is null || !LibraryKinds.IsKnown(write.Kind))
        {
            return LibraryMutation(false, "save", write.Name, null, "Nothing to keep: the page sent no code, or no kind the library keeps.", null);
        }

        try
        {
            using var library = CodeLibrary.Open(LibraryPath);
            var had = library.Find(write.Kind!, write.Name ?? string.Empty);
            var saved = library.Save(write.Kind!, write.Name ?? string.Empty, write.Content, write.Description, write.Source);
            Log.Info($"library: saved {FullNameOf(saved)} ({saved.Content.Length} chars)");
            var detail = had is null
                ? $"Saved '{saved.Name}' to the library ({LibraryKinds.Label(saved.Kind)})."
                : had.Content == saved.Content
                    ? $"The library's '{saved.Name}' already says that."
                    : $"Updated '{saved.Name}' in the library; the text it held is kept as a version.";
            return LibraryMutation(true, "save", FullNameOf(saved), detail, null, ReadLibrary());
        }
        catch (ArgumentException ex)
        {
            return LibraryMutation(false, "save", write.Name, null, ex.Message, null);
        }
    }

    private static string UpdateLibraryItem(string? fullName, LibraryWriteBody write)
    {
        if (write.Content is null)
        {
            return LibraryMutation(false, "update", fullName, null, "Nothing to save: the page sent no code.", null);
        }

        using var library = CodeLibrary.Open(LibraryPath);
        var found = FindLibraryItem(library, fullName);
        if (found is null)
        {
            return LibraryMutation(false, "update", fullName, null, NotInLibrary(fullName), ReadLibrary());
        }

        var before = found.Content;
        var saved = library.Update(found.Id, write.Content, write.Description)!;
        var detail = before == saved.Content
            ? $"The library's '{saved.Name}' already says that."
            : $"Saved '{saved.Name}' in the library.";
        return LibraryMutation(true, "update", FullNameOf(saved), detail, null, ReadLibrary());
    }

    private string RenameLibraryItem(string? fullName, string? newName)
    {
        using var library = CodeLibrary.Open(LibraryPath);
        var found = FindLibraryItem(library, fullName);
        if (found is null)
        {
            return LibraryMutation(false, "rename", fullName, null, NotInLibrary(fullName), ReadLibrary());
        }

        try
        {
            var renamed = library.Rename(found.Id, newName ?? string.Empty)!;
            RenameNameTab(FullNameOf(found), FullNameOf(renamed), LibraryProjectId, LibraryFace);
            return LibraryMutation(true, "rename", FullNameOf(renamed), $"Renamed '{found.Name}' to '{renamed.Name}'.", null, ReadLibrary());
        }
        catch (ArgumentException ex)
        {
            return LibraryMutation(false, "rename", fullName, null, ex.Message, null);
        }
    }

    private string DeleteLibraryItem(string? fullName)
    {
        using var library = CodeLibrary.Open(LibraryPath);
        var found = FindLibraryItem(library, fullName);
        if (found is null || !library.Delete(found.Id))
        {
            return LibraryMutation(false, "delete", fullName, null, NotInLibrary(fullName), ReadLibrary());
        }

        CloseNameTab(FullNameOf(found), LibraryDisplay, LibraryFace);
        Log.Info($"library: deleted {FullNameOf(found)}");
        return LibraryMutation(true, "delete", fullName, $"Deleted '{found.Name}' from the library.", null, ReadLibrary());
    }

    private static string RestoreLibraryItem(string? fullName)
    {
        using var library = CodeLibrary.Open(LibraryPath);
        var found = FindLibraryItem(library, fullName);
        if (found is null)
        {
            return LibraryMutation(false, "restore", fullName, null, NotInLibrary(fullName), ReadLibrary());
        }

        var versions = library.Versions(found.Id);
        var newest = versions.Count > 0 ? versions[0] : null;
        if (newest is null)
        {
            return LibraryMutation(false, "restore", fullName, null, $"'{found.Name}' has no earlier version.", null);
        }

        var restored = library.Restore(found.Id, newest.Id)!;
        return LibraryMutation(true, "restore", FullNameOf(restored),
            $"Put back the version of '{found.Name}' saved {newest.Saved}; the text it replaced is kept as a version too.", null, ReadLibrary());
    }

    /// <summary>
    /// Makes a new module in a workbook from a VBA item: a standard module (1) or a class (2),
    /// named as the item when the project has no component by that name, then filled with its code
    /// through the ordinary module write, so the change log and the open tabs hear of it.
    /// </summary>
    private string InsertLibraryModule(string? fullName, string? projectDisplay, int componentKind)
    {
        LibraryItem? found;
        using (var library = CodeLibrary.Open(LibraryPath))
        {
            found = FindLibraryItem(library, fullName);
        }

        if (found is null)
        {
            return LibraryMutation(false, "insertvba", fullName, null, NotInLibrary(fullName), ReadLibrary());
        }

        if (found.Kind != LibraryKinds.Vba)
        {
            return LibraryMutation(false, "insertvba", fullName, null, $"'{found.Name}' is not VBA.", null);
        }

        string? made = null;
        string? projectId = null;
        try
        {
            using var project = !string.IsNullOrWhiteSpace(projectDisplay)
                ? FindProjectByDisplayName(projectDisplay)
                : _editor.GetObject("ActiveVBProject");
            if (project is null)
            {
                return LibraryMutation(false, "insertvba", fullName, null,
                    string.IsNullOrWhiteSpace(projectDisplay) ? "No VBA project is open to put the module in." : $"No open project named '{projectDisplay}'.", null);
            }

            projectId = ProjectReader.Identity(project).Id;
            using var components = project.GetObject("VBComponents");
            using var added = components?.CallObject("Add", componentKind);
            if (added is null)
            {
                return LibraryMutation(false, "insertvba", fullName, null, "The VBA project did not take a new module (is it locked, or running?).", null);
            }

            made = added.GetString("Name");
            // The library's name when it is free, else the first free one after it: GreetTools2.
            var stem = LibraryModuleName(found.Name);
            string? wanted = null;
            for (var n = 1; stem is not null && n < 100 && wanted is null; n++)
            {
                var suffix = n == 1 ? "" : n.ToString(System.Globalization.CultureInfo.InvariantCulture);
                var candidate = (stem.Length + suffix.Length > 31 ? stem[..(31 - suffix.Length)] : stem) + suffix;
                if (!ComponentExists(components!, candidate))
                {
                    wanted = candidate;
                }
            }

            if (wanted is not null)
            {
                try
                {
                    added.SetString("Name", wanted);
                    made = added.GetString("Name");
                }
                catch (Exception ex)
                {
                    // Kept under the name VBA gave it; the module is still made.
                    Log.Info($"library: module could not be named {wanted}: {ex.Message}");
                }
            }
        }
        catch (Exception ex)
        {
            Log.Error("library: a module could not be made", ex);
            return LibraryMutation(false, "insertvba", fullName, null, $"The module could not be made: {ex.Message}", null);
        }

        var display = DisplayFromProjectId(projectId) ?? projectDisplay;
        ComponentsChanged();
        var refusal = made is null ? "The new module has no name VBA reports." : WriteModule(made, found.Content.Replace("\n", "\r\n"), projectId);
        if (made is not null)
        {
            ShowModule(made, display);
        }

        Log.Info($"library: inserted {FullNameOf(found)} as {made} in {display}");
        var what = componentKind == 2 ? "class module" : "module";
        return refusal is null
            ? LibraryMutation(true, "insertvba", fullName, $"Made {what} {made} in {display} from the library's '{found.Name}'.", null, null, made)
            : LibraryMutation(false, "insertvba", fullName, null, $"The {what} {made} was made in {display}, but its code was not written: {refusal}", null, made);
    }

    /// <summary>A library name as a VBA component name, or null when it cannot be one.</summary>
    private static string? LibraryModuleName(string name)
    {
        var cleaned = new string([.. name.Where(c => char.IsAsciiLetterOrDigit(c) || c == '_')]);
        if (cleaned.Length == 0 || !char.IsAsciiLetter(cleaned[0]))
        {
            return null;
        }

        return cleaned.Length > 31 ? cleaned[..31] : cleaned;
    }

    private static bool ComponentExists(DispatchObject components, string name)
    {
        var count = components.GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            using var component = components.GetItem(i);
            if (string.Equals(component?.GetString("Name"), name, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static string LibraryMutation(bool ok, string action, string? item, string? detail, string? refusal, LibraryFolderReply? workbook, string? module = null) =>
        JsonSerializer.Serialize(
            new LibraryMutationReply(ok, "library." + action, LibraryDisplay, item, detail, refusal, workbook, module),
            LibraryJsonContext.Default.LibraryMutationReply);
}
