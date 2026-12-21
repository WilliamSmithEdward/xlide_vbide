using System.Globalization;
using System.Text;
using System.Text.Json;
using Xlide.Vbe.Core.Scripts;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Scripts;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * OFFICE SCRIPTS: the .osts files in the user's OneDrive, each editable in a tab of its own.
 *
 * Excel keeps every Office Script as a file in OneDrive under Documents\Office Scripts, and
 * OneDrive syncs that folder to the PC; the files are the whole of the script (OfficeScripts in
 * Core says what they hold). So nothing here goes through Excel: the list is the folder, an open
 * is a read, a save is a write, and OneDrive carries the change to the cloud, where Excel for
 * the web, the Automate tab and Power Automate pick it up.
 *
 * A save checks that the file is as it was read (its stamp), because OneDrive or Excel may have
 * written a newer version since: that one is never written over without the developer seeing it.
 * Writes go through a temporary file beside the script and a move, so a script is never left
 * half written; the temporary name starts with ~$, which OneDrive does not sync.
 *
 * The tabs are the item tabs with the "osts" face, all under one pseudo-project, and requests come
 * over the names channel with a "scripts." prefix, so Ctrl+S applies them with names and Python.
 */
internal sealed partial class AddInSession
{
    private const string ScriptsActionPrefix = "scripts.";

    private string HandleScriptsOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("script", out var script);

        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return string.Equals(action, "list", StringComparison.OrdinalIgnoreCase)
                ? JsonSerializer.Serialize(new ScriptsListReply(true, HostApp.Name, [], null), ScriptsJsonContext.Default.ScriptsListReply)
                : ScriptMutation(false, action, script, null, "Office Scripts belong to Excel.", null);
        }

        switch (action.ToLowerInvariant())
        {
            case "list":
                return JsonSerializer.Serialize(
                    new ScriptsListReply(true, HostApp.Name, [ReadScripts()], null),
                    ScriptsJsonContext.Default.ScriptsListReply);
            case "open":
                return OpenScript(script);
            case "update":
                return WriteScript(script, ReadScriptBody(body));
            case "create":
                return CreateScript(
                    args.TryGetValue("name", out var name) ? name : null,
                    ReadScriptBody(body).Body,
                    args.TryGetValue("folder", out var into) ? into : null);
            case "addfolder":
                // With a folder named, as the api or a typed path would; without one, the picker,
                // which OnNamesRequested raises off the page's message callback instead.
                return AddScriptFolder(args.TryGetValue("folder", out var added) ? added : null);
            case "removefolder":
                return RemoveScriptFolder(args.TryGetValue("folder", out var removed) ? removed : null);
            case "rename":
                return RenameScript(script, args.TryGetValue("newName", out var newName) ? newName : null);
            case "delete":
                return DeleteScript(script);
            case "reveal":
                return RevealScript(script, args.TryGetValue("folder", out var shown) ? shown : null);
            default:
                return ScriptMutation(false, action, script, null, $"Unknown Office Scripts action '{action}'.", null);
        }
    }

    private static ScriptWriteBody ReadScriptBody(string body) =>
        string.IsNullOrWhiteSpace(body)
            ? new ScriptWriteBody(null, null)
            : JsonSerializer.Deserialize(body, ScriptsJsonContext.Default.ScriptWriteBody) ?? new ScriptWriteBody(null, null);

    /// <summary>
    /// The folders scripts are listed from: the Office Scripts folders of this user's OneDrives,
    /// the default one first, then any other signed in (a work account beside a personal one),
    /// listed whether or not they exist yet; then the folders the developer added.
    /// </summary>
    private IReadOnlyList<ScriptLocation> ScriptFolders()
    {
        var roots = new List<string?>
        {
            Environment.GetEnvironmentVariable("OneDrive"),
            Environment.GetEnvironmentVariable("OneDriveCommercial"),
            Environment.GetEnvironmentVariable("OneDriveConsumer"),
        };

        try
        {
            using var accounts = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\OneDrive\Accounts");
            foreach (var account in accounts?.GetSubKeyNames() ?? [])
            {
                using var key = accounts!.OpenSubKey(account);
                roots.Add(key?.GetValue("UserFolder") as string);
            }
        }
        catch (Exception ex)
        {
            Log.Info($"scripts: OneDrive accounts unreadable: {ex.Message}");
        }

        // A OneDrive that is not on this PC (its folder gone) has no scripts to show here.
        return OfficeScripts.Locations(
            roots.Where(root => !string.IsNullOrWhiteSpace(root) && Directory.Exists(root)),
            _settings.OfficeScriptFolders ?? []);
    }

    /// <summary>Every script file, each with the full name the page knows it by.</summary>
    private static List<(string FullName, string Path, string Location)> ScriptFiles(IReadOnlyList<ScriptLocation> folders)
    {
        var existing = folders.Where(one => Directory.Exists(one.Path)).ToList();
        var prefix = existing.Count > 1;
        var files = new List<(string, string, string)>();
        foreach (var (folder, location, _) in existing)
        {
            IEnumerable<string> paths;
            try
            {
                paths = Directory.EnumerateFiles(folder, "*" + OfficeScripts.Extension, SearchOption.TopDirectoryOnly);
            }
            catch (Exception ex)
            {
                Log.Info($"scripts: {folder} unreadable: {ex.Message}");
                continue;
            }

            foreach (var path in paths.Order(StringComparer.OrdinalIgnoreCase))
            {
                var fileName = Path.GetFileName(path);
                if (fileName.StartsWith("~$", StringComparison.Ordinal))
                {
                    continue;
                }

                var name = OfficeScripts.NameOf(fileName);
                files.Add((prefix ? $"{location}/{name}" : name, path, location));
            }
        }

        return files;
    }

    private ScriptsFolderReply ReadScripts()
    {
        var folders = ScriptFolders();
        var scripts = new List<ScriptReply>();
        foreach (var (fullName, path, location) in ScriptFiles(folders))
        {
            scripts.Add(ReadScriptFile(fullName, path, location));
        }

        // A new script goes where Excel looks: the first OneDrive's folder, else the first
        // added folder that is there.
        var target = folders.FirstOrDefault(one => !one.Added)?.Path
            ?? folders.FirstOrDefault(one => Directory.Exists(one.Path))?.Path;
        var refusal = folders.Count == 0
            ? "No OneDrive folder on this PC, and no folder added. Office Scripts live in OneDrive (Documents\\Office Scripts): sign in to OneDrive and let it sync, or right-click Office Scripts and Add Folder... for .osts files kept elsewhere."
            : null;
        var locations = folders
            .Select(one => new ScriptLocationReply(one.Label, one.Path, Directory.Exists(one.Path), one.Added))
            .ToArray();
        return new ScriptsFolderReply(ScriptsProjectId, ScriptsDisplay, [.. scripts], refusal, target, target is not null && Directory.Exists(target), locations);
    }

    private static ScriptReply ReadScriptFile(string fullName, string path, string location)
    {
        var name = OfficeScripts.NameOf(Path.GetFileName(path));
        try
        {
            var info = new FileInfo(path);
            var stamp = OfficeScripts.Stamp(info.LastWriteTimeUtc, info.Length);
            var modified = info.LastWriteTimeUtc.ToString("o", CultureInfo.InvariantCulture);
            var text = OfficeScripts.TryRead(File.ReadAllText(path));
            return text is null
                ? new ScriptReply(fullName, name, location, string.Empty, string.Empty, stamp, modified,
                    $"{Path.GetFileName(path)} is not an Office Script file Excel wrote (no code in it), so it is not opened here.")
                : new ScriptReply(fullName, name, location, text.Body, text.Description, stamp, modified, null);
        }
        catch (Exception ex)
        {
            // Most often a file OneDrive keeps online only and cannot fetch right now.
            return new ScriptReply(fullName, name, location, string.Empty, string.Empty, string.Empty, string.Empty,
                $"{Path.GetFileName(path)} could not be read: {ex.Message}");
        }
    }

    private (string? Path, string? FullName, string? Refusal) ResolveScript(string? script)
    {
        if (string.IsNullOrWhiteSpace(script))
        {
            return (null, null, "No script was named.");
        }

        foreach (var (fullName, path, _) in ScriptFiles(ScriptFolders()))
        {
            if (string.Equals(fullName, script.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                return (path, fullName, null);
            }
        }

        return (null, null, $"There is no Office Script '{script}' any more. It may have been renamed, moved or deleted outside xlide; the list is reloaded.");
    }

    private string OpenScript(string? script)
    {
        var (path, fullName, refusal) = ResolveScript(script);
        if (path is null)
        {
            CloseNameTab(script ?? string.Empty, ScriptsDisplay, ScriptFace);
            return ScriptMutation(false, "open", script, null, refusal, ReadScripts());
        }

        OpenOrActivateNameTab(fullName!, ScriptsProjectId, ScriptFace);
        return ScriptMutation(true, "open", fullName, null, null, null);
    }

    private string WriteScript(string? script, ScriptWriteBody write)
    {
        if (write.Body is null)
        {
            return ScriptMutation(false, "update", script, null, "Nothing to save: the page sent no code.", null);
        }

        var (path, fullName, refusal) = ResolveScript(script);
        if (path is null)
        {
            return ScriptMutation(false, "update", script, null, refusal, ReadScripts());
        }

        try
        {
            var info = new FileInfo(path);
            var stamp = OfficeScripts.Stamp(info.LastWriteTimeUtc, info.Length);
            if (!string.IsNullOrEmpty(write.Stamp) && !string.Equals(stamp, write.Stamp, StringComparison.Ordinal))
            {
                return ScriptMutation(false, "update", fullName, null,
                    $"'{fullName}' changed on disk after it was opened here (OneDrive synced a newer version, or it was saved in Excel), so it was not written over. Your code stays in the tab: copy what you need, discard the changes to load the newer version, and save again.",
                    ReadScripts());
            }

            var bytes = File.ReadAllBytes(path);
            var hadBom = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF;
            var json = new UTF8Encoding(false).GetString(bytes, hadBom ? 3 : 0, bytes.Length - (hadBom ? 3 : 0));
            var updated = OfficeScripts.WithBody(json, write.Body);
            if (updated is null)
            {
                return ScriptMutation(false, "update", fullName, null, $"'{fullName}' is not an Office Script file Excel wrote, so it was not changed.", ReadScripts());
            }

            if (string.Equals(OfficeScripts.TryRead(json)?.Body, OfficeScripts.Normalize(write.Body), StringComparison.Ordinal))
            {
                return ScriptMutation(true, "update", fullName, $"'{fullName}' already says that.", null, ReadScripts());
            }

            WriteFileWhole(path, updated, hadBom);
            Log.Info($"scripts: wrote {fullName} ({write.Body.Length} chars)");
            return ScriptMutation(true, "update", fullName, $"Saved Office Script '{fullName}'. OneDrive syncs it to Excel.", null, ReadScripts());
        }
        catch (Exception ex)
        {
            return ScriptMutation(false, "update", fullName, null, $"'{fullName}' could not be written: {ex.Message}", ReadScripts());
        }
    }

    /// <summary>Writes a file through a temporary file beside it, so it is never left half written.</summary>
    private static void WriteFileWhole(string path, string text, bool withBom)
    {
        var folder = Path.GetDirectoryName(path)!;
        var temp = Path.Combine(folder, "~$" + Guid.NewGuid().ToString("N")[..12] + ".xlide");
        try
        {
            File.WriteAllText(temp, text, new UTF8Encoding(withBom));
            File.Move(temp, path, overwrite: true);
        }
        finally
        {
            if (File.Exists(temp))
            {
                File.Delete(temp);
            }
        }
    }

    private string CreateScript(string? name, string? body, string? into)
    {
        var fileName = OfficeScripts.FileNameFor(name, out var refusal);
        if (fileName is null)
        {
            return ScriptMutation(false, "create", name, null, refusal, null);
        }

        var folders = ScriptFolders();
        if (folders.Count == 0)
        {
            return ScriptMutation(false, "create", name, null, "There is no folder to keep the script in: no OneDrive on this PC, and no folder added. Sign in to OneDrive and let it sync, or Add Folder..., then try again.", ReadScripts());
        }

        string folder;
        if (string.IsNullOrWhiteSpace(into))
        {
            folder = folders.FirstOrDefault(one => !one.Added)?.Path ?? folders[0].Path;
        }
        else if (FindLocation(folders, into) is { } chosen)
        {
            folder = chosen.Path;
        }
        else
        {
            return ScriptMutation(false, "create", name, null, $"{into} is not one of the Office Scripts folders any more.", ReadScripts());
        }

        var path = Path.Combine(folder, fileName);
        if (File.Exists(path))
        {
            return ScriptMutation(false, "create", name, null, $"There is already a script called '{OfficeScripts.NameOf(fileName)}'.", ReadScripts());
        }

        try
        {
            Directory.CreateDirectory(folder);
            WriteFileWhole(path, OfficeScripts.NewFile(string.IsNullOrWhiteSpace(body) ? OfficeScripts.StarterBody : body), withBom: false);
        }
        catch (Exception ex)
        {
            return ScriptMutation(false, "create", name, null, $"The script could not be made in {folder}: {ex.Message}", ReadScripts());
        }

        var listed = ReadScripts();
        var fullName = ScriptFiles(ScriptFolders()).FirstOrDefault(one => string.Equals(one.Path, path, StringComparison.OrdinalIgnoreCase)).FullName
            ?? OfficeScripts.NameOf(fileName);
        Log.Info($"scripts: created {path}");
        OpenOrActivateNameTab(fullName, ScriptsProjectId, ScriptFace);
        return ScriptMutation(true, "create", fullName, $"Made Office Script '{fullName}' in {folder}.", null, listed);
    }

    private string RenameScript(string? script, string? newName)
    {
        var (path, fullName, refusal) = ResolveScript(script);
        if (path is null)
        {
            return ScriptMutation(false, "rename", script, null, refusal, ReadScripts());
        }

        var fileName = OfficeScripts.FileNameFor(newName, out var nameRefusal);
        if (fileName is null)
        {
            return ScriptMutation(false, "rename", fullName, null, nameRefusal, null);
        }

        var target = Path.Combine(Path.GetDirectoryName(path)!, fileName);
        var caseOnly = string.Equals(target, path, StringComparison.OrdinalIgnoreCase);
        if (string.Equals(target, path, StringComparison.Ordinal))
        {
            return ScriptMutation(true, "rename", fullName, $"'{fullName}' already has that name.", null, ReadScripts());
        }

        if (!caseOnly && File.Exists(target))
        {
            return ScriptMutation(false, "rename", fullName, null, $"There is already a script called '{OfficeScripts.NameOf(fileName)}'.", ReadScripts());
        }

        try
        {
            if (caseOnly)
            {
                // Windows keeps the old casing on a rename that only changes case: go through a
                // temporary name.
                var temp = Path.Combine(Path.GetDirectoryName(path)!, "~$" + Guid.NewGuid().ToString("N")[..12] + ".xlide");
                File.Move(path, temp);
                File.Move(temp, target);
            }
            else
            {
                File.Move(path, target);
            }
        }
        catch (Exception ex)
        {
            return ScriptMutation(false, "rename", fullName, null, $"'{fullName}' could not be renamed: {ex.Message}", ReadScripts());
        }

        var newFullName = ScriptFiles(ScriptFolders()).FirstOrDefault(one => string.Equals(one.Path, target, StringComparison.OrdinalIgnoreCase)).FullName
            ?? OfficeScripts.NameOf(fileName);
        RenameNameTab(fullName!, newFullName, ScriptsProjectId, ScriptFace);
        Log.Info($"scripts: renamed {path} to {target}");
        return ScriptMutation(true, "rename", newFullName, $"Renamed '{fullName}' to '{newFullName}'.", null, ReadScripts());
    }

    private string DeleteScript(string? script)
    {
        var (path, fullName, refusal) = ResolveScript(script);
        if (path is null)
        {
            CloseNameTab(script ?? string.Empty, ScriptsDisplay, ScriptFace);
            return ScriptMutation(false, "delete", script, null, refusal, ReadScripts());
        }

        if (!Win32.RecycleFile(path))
        {
            return ScriptMutation(false, "delete", fullName, null, $"'{fullName}' could not be moved to the Recycle Bin, so it was left where it is.", ReadScripts());
        }

        CloseNameTab(fullName!, ScriptsDisplay, ScriptFace);
        Log.Info($"scripts: recycled {path}");
        return ScriptMutation(true, "delete", fullName, $"Moved '{fullName}' to the Recycle Bin. OneDrive removes it from Excel's list too.", null, ReadScripts());
    }

    private string RevealScript(string? script, string? inFolder)
    {
        string? path = null;
        if (!string.IsNullOrWhiteSpace(script))
        {
            (path, _, var refusal) = ResolveScript(script);
            if (path is null)
            {
                return ScriptMutation(false, "reveal", script, null, refusal, ReadScripts());
            }
        }

        var folders = ScriptFolders();
        var folder = path is not null ? null
            : !string.IsNullOrWhiteSpace(inFolder) ? FindLocation(folders, inFolder) is { } named && Directory.Exists(named.Path) ? named.Path : null
            : folders.Select(one => one.Path).FirstOrDefault(Directory.Exists);
        if (path is null && folder is null)
        {
            return ScriptMutation(false, "reveal", script, null, "There is no Office Scripts folder on this PC yet: Excel makes it with the first script, or New Office Script does.", ReadScripts());
        }

        var result = path is not null
            ? Win32.ShellExecute(0, "open", "explorer.exe", $"/select,\"{path}\"", null, Win32.ShowNormal)
            : Win32.ShellExecute(0, "open", folder!, null, null, Win32.ShowNormal);
        return (long)result <= Win32.ShellExecuteFailure
            ? ScriptMutation(false, "reveal", script, null, "File Explorer did not open.", null)
            : ScriptMutation(true, "reveal", script, null, null, null);
    }

    /// <summary>The listed folder that is <paramref name="folder"/>, compared as full paths.</summary>
    private static ScriptLocation? FindLocation(IReadOnlyList<ScriptLocation> folders, string folder)
    {
        var wanted = FullFolder(folder);
        return wanted is null ? null : folders.FirstOrDefault(one => string.Equals(FullFolder(one.Path), wanted, StringComparison.OrdinalIgnoreCase));
    }

    private static string? FullFolder(string folder)
    {
        try
        {
            return Path.GetFullPath(folder.Trim()).TrimEnd('\\', '/');
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return null;
        }
    }

    /// <summary>
    /// Add Folder..., with the picker: modal to the window the developer is looking at. That is
    /// the editor's frame when it shows, and otherwise no owner at all, because a dialog owned by
    /// the hidden frame (xlide opened from the ribbon) comes up behind xlide.exe.
    /// </summary>
    private string ChooseScriptFolder()
    {
        var folders = ScriptFolders();
        var startAt = folders.LastOrDefault(one => one.Added && Directory.Exists(one.Path))?.Path
            ?? folders.Select(one => one.Path).FirstOrDefault(Directory.Exists);
        var chosen = FolderPicker.Choose(
            _frameVisible && !_handsOff ? Xlide.Vbe.Shim.Editor.CodePaneTracker.MainWindow() : 0,
            "Add a folder of Office Scripts (.osts files)",
            startAt);
        return chosen is null
            ? ScriptMutation(false, "addFolder", null, null, null, ReadScripts())
            : AddScriptFolder(chosen);
    }

    /// <summary>
    /// Lists <paramref name="folder"/> under Office Scripts from now on (settings:
    /// officeScripts.folders). Without a folder there is nothing to add: the picker is
    /// <see cref="ChooseScriptFolder"/>.
    /// </summary>
    private string AddScriptFolder(string? folder)
    {
        if (string.IsNullOrWhiteSpace(folder))
        {
            return ScriptMutation(false, "addFolder", null, null, "No folder was chosen.", null);
        }

        var full = FullFolder(folder);
        if (full is null || !Directory.Exists(full))
        {
            return ScriptMutation(false, "addFolder", null, null, $"There is no folder {folder.Trim()} on this PC.", ReadScripts());
        }

        if (FindLocation(ScriptFolders(), full) is { } listed)
        {
            return ScriptMutation(true, "addFolder", null, $"{full} is already listed, as '{listed.Label}'.", null, ReadScripts());
        }

        var before = ScriptFiles(ScriptFolders());
        _settings = _settings with { OfficeScriptFolders = [.. _settings.OfficeScriptFolders ?? [], full] };
        SaveSettings();
        FollowScriptNames(before);

        var count = ScriptFiles(ScriptFolders()).Count(one => string.Equals(FullFolder(Path.GetDirectoryName(one.Path)!), full, StringComparison.OrdinalIgnoreCase));
        Log.Info($"scripts: added the folder {full} ({count} script(s))");
        return ScriptMutation(true, "addFolder", null, $"Added {full}: {count} Office Script{(count == 1 ? "" : "s")}.", null, ReadScripts());
    }

    /// <summary>Stops listing an added folder. Its files stay where they are; their tabs close.</summary>
    private string RemoveScriptFolder(string? folder)
    {
        var folders = ScriptFolders();
        if (string.IsNullOrWhiteSpace(folder) || FindLocation(folders, folder) is not { } location)
        {
            return ScriptMutation(false, "removeFolder", null, null, $"{folder} is not one of the Office Scripts folders.", ReadScripts());
        }

        if (!location.Added)
        {
            return ScriptMutation(false, "removeFolder", null, null, $"'{location.Label}' is a OneDrive's own Office Scripts folder, which is always listed.", ReadScripts());
        }

        var before = ScriptFiles(folders);
        var wanted = FullFolder(location.Path);
        foreach (var (fullName, path, _) in before)
        {
            if (string.Equals(FullFolder(Path.GetDirectoryName(path)!), wanted, StringComparison.OrdinalIgnoreCase))
            {
                CloseNameTab(fullName, ScriptsDisplay, ScriptFace);
            }
        }

        _settings = _settings with
        {
            OfficeScriptFolders = [.. (_settings.OfficeScriptFolders ?? []).Where(one => !string.Equals(FullFolder(one), wanted, StringComparison.OrdinalIgnoreCase))],
        };
        SaveSettings();
        FollowScriptNames(before);
        Log.Info($"scripts: removed the folder {location.Path}");
        return ScriptMutation(true, "removeFolder", null, $"Stopped listing {location.Path}. Its files are still there.", null, ReadScripts());
    }

    /// <summary>
    /// A script's full name carries its folder's label only while more than one folder is there,
    /// so adding or removing a folder can rename the scripts of the others: their open tabs
    /// follow, matched by file.
    /// </summary>
    private void FollowScriptNames(List<(string FullName, string Path, string Location)> before)
    {
        var after = ScriptFiles(ScriptFolders()).ToDictionary(one => one.Path, one => one.FullName, StringComparer.OrdinalIgnoreCase);
        foreach (var (fullName, path, _) in before)
        {
            if (after.TryGetValue(path, out var now) && !string.Equals(now, fullName, StringComparison.Ordinal))
            {
                RenameNameTab(fullName, now, ScriptsProjectId, ScriptFace);
            }
        }
    }

    private static string ScriptMutation(bool ok, string action, string? script, string? detail, string? refusal, ScriptsFolderReply? workbook) =>
        JsonSerializer.Serialize(
            new ScriptMutationReply(ok, "scripts." + action, ScriptsDisplay, script, detail, refusal, workbook),
            ScriptsJsonContext.Default.ScriptMutationReply);
}
