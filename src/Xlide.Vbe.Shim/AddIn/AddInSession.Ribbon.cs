using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core.Ribbon;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Ribbon;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * RIBBON XML: a workbook's custom UI parts (customUI14.xml, customUI.xml) and their pictures,
 * each part editable in a tab of its own - what the Office RibbonX Editor does, for the workbooks
 * open in Excel.
 *
 * The custom UI is in the FILE and nowhere else: the object model can neither read nor write it,
 * Excel reads it when it opens the file, and it carries it over unchanged when it saves. So a
 * list reads the file beside the open workbook (RibbonPackage in Core), and an apply has to
 * save the workbook, close it, write the file and open it again - which is the only way Excel
 * shows a changed ribbon. The page says so and asks before every apply; nothing here closes a
 * workbook the developer did not agree to close.
 *
 * Every part written is checked first (well-formed, a customUI root), and the file is written
 * through a copy, so a refusal or a failure leaves the workbook as it was - and opened again.
 *
 * The tabs are the item tabs with the "rbx" face, under the workbook's project, and requests come
 * over the names channel with a "ribbon." prefix, like Python cells.
 */
internal sealed partial class AddInSession
{
    private const string RibbonActionPrefix = "ribbon.";

    /// <summary>The largest picture sent to the page as a thumbnail; a larger one is listed without it.</summary>
    private const long MostThumbnailBytes = 512 * 1024;

    /// <summary>The module generated callbacks go into when the page names none.</summary>
    private const string RibbonCallbacksModule = "RibbonCallbacks";

    private string HandleRibbonOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var project);
        args.TryGetValue("part", out var part);

        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return string.Equals(action, "list", StringComparison.OrdinalIgnoreCase)
                ? JsonSerializer.Serialize(new RibbonListReply(true, HostApp.Name, [], null), RibbonJsonContext.Default.RibbonListReply)
                : RibbonMutation(false, action, project, part, null, "Ribbon XML is edited here for Excel workbooks.", null);
        }

        switch (action.ToLowerInvariant())
        {
            case "list":
                return JsonSerializer.Serialize(GatherRibbons(), RibbonJsonContext.Default.RibbonListReply);
            case "open":
                return OpenRibbonPart(project, part, args.TryGetValue("allowNew", out var allow) && allow == "1");
            case "apply":
                return ApplyRibbon(project, body);
            case "callbacks":
                return WriteRibbonCallbacks(project, body);
            case "close":
                // A part removed, or a new one discarded, before it reached the file: its tab goes.
                var kind = RibbonPackage.KindOf(part);
                var closed = kind is not null && CloseNameTab(RibbonPackage.NameOf(kind.Value), project, RibbonFace);
                return RibbonMutation(true, "close", project, part, closed ? "closed" : null, null, null);
            default:
                return RibbonMutation(false, action, project, part, null, $"Unknown ribbon action '{action}'.", null);
        }
    }

    private RibbonListReply GatherRibbons()
    {
        var results = new List<RibbonWorkbookReply>();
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

                if (openBooks.TryGetValue(display, out var book))
                {
                    results.Add(ReadWorkbookRibbon(book, projectId, display));
                    continue;
                }

                // Add-ins (.xlam) are not in Workbooks, but Workbooks("x.xlam") still finds one.
                using var addIn = FindWorkbookWithRetry(display);
                if (addIn is not null)
                {
                    results.Add(ReadWorkbookRibbon(addIn, projectId, display));
                }
            }
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new RibbonListReply(true, HostApp.Name, [.. results], null);
    }

    /// <summary>A workbook's custom UI, read from its file; or a note saying why it has none to read.</summary>
    private static RibbonWorkbookReply ReadWorkbookRibbon(DispatchObject book, string projectId, string display)
    {
        var fullName = book.TryGetString("FullName", out var named) ? named : null;
        var isAddIn = book.TryGetBool("IsAddin", out var addIn) && addIn;
        var path = LocalFileOf(fullName);
        if (path is null || !Path.IsPathFullyQualified(path) || !File.Exists(path))
        {
            var web = fullName is not null && fullName.StartsWith("http", StringComparison.OrdinalIgnoreCase);
            return new RibbonWorkbookReply(projectId, display, null, [], null,
                web
                    ? $"{display} is opened from the web and is not synced to a folder on this PC, so its file cannot be edited here. Sync it with OneDrive, or save a copy on this PC."
                    : $"{display} has not been saved yet. Save it (as .xlsm, or .xlam for an add-in) to give it a custom ribbon: the ribbon is kept in the file.",
                isAddIn);
        }

        if (!RibbonPackage.CanHoldCustomUI(path))
        {
            return new RibbonWorkbookReply(projectId, display, path, [], null,
                $"An {Path.GetExtension(path)} workbook cannot hold a custom ribbon. Save it as .xlsm (or .xlam for an add-in) first.",
                isAddIn);
        }

        return ReadRibbonFile(projectId, display, path, isAddIn);
    }

    private static RibbonWorkbookReply ReadRibbonFile(string projectId, string display, string path, bool isAddIn)
    {
        try
        {
            var parts = RibbonPackage.Read(path)
                .Select(part => new RibbonPartReply(
                    part.Name,
                    part.Kind == RibbonPartKind.Office2010 ? "2010" : "2007",
                    part.Text,
                    HashOf(part.Text),
                    [.. part.Images.Select(Describe)]))
                .ToArray();
            return new RibbonWorkbookReply(projectId, display, path, parts, null, null, isAddIn);
        }
        catch (Exception ex) when (ex is RibbonPackageException or IOException or UnauthorizedAccessException or InvalidDataException)
        {
            return new RibbonWorkbookReply(projectId, display, path, [], $"The ribbon of {display} could not be read: {ex.Message}", null, isAddIn);
        }

        static RibbonImageReply Describe(RibbonImage image)
        {
            var extension = Path.GetExtension(image.Path).TrimStart('.').ToLowerInvariant();
            var mime = extension switch
            {
                "png" => "image/png",
                "jpg" or "jpeg" => "image/jpeg",
                "gif" => "image/gif",
                "bmp" => "image/bmp",
                "ico" => "image/x-icon",
                _ => null,
            };
            var data = mime is not null && image.Bytes.Length <= MostThumbnailBytes
                ? $"data:{mime};base64,{Convert.ToBase64String(image.Bytes)}"
                : null;
            return new RibbonImageReply(image.Id, image.Path, image.Bytes.Length, data);
        }
    }

    /// <summary>What a part said when read, so a write can tell whether anything changed it since. Line endings do not count.</summary>
    private static string HashOf(string text) =>
        Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(text.ReplaceLineEndings("\n"))))[..16];

    /// <summary>The file on this PC behind a workbook's FullName, through OneDrive's sync roots when it is a web address.</summary>
    private static string? LocalFileOf(string? fullName) => SyncedPath.ToLocal(fullName, OneDriveSyncRoots());

    private static List<(string UrlNamespace, string MountPoint)> OneDriveSyncRoots()
    {
        var roots = new List<(string, string)>();
        try
        {
            using var providers = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\SyncEngines\Providers\OneDrive");
            foreach (var name in providers?.GetSubKeyNames() ?? [])
            {
                using var provider = providers!.OpenSubKey(name);
                if (provider?.GetValue("UrlNamespace") is string url && provider.GetValue("MountPoint") is string mount)
                {
                    roots.Add((url, mount));
                }
            }
        }
        catch (Exception ex)
        {
            Log.Info($"ribbon: OneDrive sync roots unreadable: {ex.Message}");
        }

        return roots;
    }

    private string OpenRibbonPart(string? project, string? part, bool allowNew)
    {
        var kind = RibbonPackage.KindOf(part);
        if (kind is null)
        {
            return RibbonMutation(false, "open", project, part, null, $"'{part}' is not a custom UI part; the parts are {RibbonPackage.Name2010} and {RibbonPackage.Name2007}.", null);
        }

        var name = RibbonPackage.NameOf(kind.Value);
        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return RibbonMutation(false, "open", project, name, null, refusal, null);
            }

            var workbook = ReadWorkbookRibbon(book, projectId!, display!);
            if (workbook.Note is { } note)
            {
                return RibbonMutation(false, "open", display, name, null, note, workbook);
            }

            if (!allowNew && !workbook.Parts.Any(one => string.Equals(one.FullName, name, StringComparison.OrdinalIgnoreCase)))
            {
                CloseNameTab(name, display, RibbonFace);
                return RibbonMutation(false, "open", display, name, null, $"{display} has no {name} any more.", workbook);
            }

            OpenOrActivateNameTab(name, projectId!, RibbonFace);
            return RibbonMutation(true, "open", display, name, null, null, null);
        }
    }

    /// <summary>
    /// Writes the page's changes into the workbook's file: saves the workbook, closes it, writes,
    /// and opens it again, with the code panes and ribbon tabs it had open.
    /// </summary>
    private string ApplyRibbon(string? project, string body)
    {
        RibbonApplyBody? request;
        try
        {
            request = string.IsNullOrWhiteSpace(body) ? null : JsonSerializer.Deserialize(body, RibbonJsonContext.Default.RibbonApplyBody);
        }
        catch (JsonException ex)
        {
            return RibbonMutation(false, "apply", project, null, null, $"The page sent changes that could not be read: {ex.Message}", null);
        }

        if (request is null)
        {
            return RibbonMutation(false, "apply", project, null, null, "The page sent no changes.", null);
        }

        var (changes, changeRefusal) = ToChanges(request);
        if (changes is null)
        {
            return RibbonMutation(false, "apply", project, null, null, changeRefusal, null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        if (book is null)
        {
            return RibbonMutation(false, "apply", project, null, null, refusal, null);
        }

        RibbonWorkbookReply before;
        string path;
        bool isAddIn;
        DispatchObject? app = null;
        List<string> panes;
        List<string> ribbonTabs;
        string? activeRibbon;
        try
        {
            before = ReadWorkbookRibbon(book, projectId!, display!);
            if (before.Note is { } note)
            {
                return RibbonMutation(false, "apply", display, null, null, note, before);
            }

            if (before.Refusal is { } unreadable)
            {
                return RibbonMutation(false, "apply", display, null, null, unreadable, before);
            }

            path = before.Path!;
            isAddIn = before.IsAddIn;

            // Somebody else wrote the ribbon since the page read it (the RibbonX Editor, or a
            // copy saved over it): that is never written over unseen.
            foreach (var (name, hash) in request.Base ?? [])
            {
                var now = before.Parts.FirstOrDefault(one => string.Equals(one.FullName, name, StringComparison.OrdinalIgnoreCase))?.Hash ?? string.Empty;
                if (!string.Equals(now, hash ?? string.Empty, StringComparison.Ordinal))
                {
                    return RibbonMutation(false, "apply", display, name, null,
                        $"{name} in {display} changed in the file after it was opened here, so it was not written over. Copy what you need, discard your changes to see the file's version, and apply again.",
                        before);
                }
            }

            if (changes.IsEmpty)
            {
                return RibbonMutation(true, "apply", display, null, $"The ribbon of {display} already says that.", null, before);
            }

            if (book.TryGetBool("ReadOnly", out var readOnly) && readOnly)
            {
                return RibbonMutation(false, "apply", display, null, null, $"{display} is open read-only, so its file cannot be changed.", before);
            }

            if ((File.GetAttributes(path) & FileAttributes.ReadOnly) != 0)
            {
                return RibbonMutation(false, "apply", display, null, null, $"{path} is a read-only file, so its ribbon cannot be changed.", before);
            }

            // What to put back after the reopen: the module panes and the ribbon tabs it had.
            panes = ReadOpenModules()?
                .Where(pane => pane.Project is not null && string.Equals(pane.Project, display, StringComparison.OrdinalIgnoreCase))
                .Select(pane => pane.Name)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList() ?? [];
            ribbonTabs = _nameTabs
                .Where(tab => string.Equals(tab.Face, RibbonFace, StringComparison.Ordinal) && string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
                .Select(tab => tab.FullName)
                .ToList();
            activeRibbon = _activeNameTab is { } shown && string.Equals(shown.Face, RibbonFace, StringComparison.Ordinal)
                && string.Equals(shown.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)
                ? shown.FullName
                : null;

            if (!(book.TryGetBool("Saved", out var saved) && saved))
            {
                try
                {
                    book.Invoke("Save");
                }
                catch (Exception ex)
                {
                    return RibbonMutation(false, "apply", display, null, null, $"Excel did not save {display}, so it was not closed and nothing was written: {ex.Message}", before);
                }
            }

            app = book.GetObject("Application");
            if (app is null)
            {
                return RibbonMutation(false, "apply", display, null, null, "Excel could not be reached.", before);
            }

            // Closed without its BeforeClose: a handler that asks, cancels or saves elsewhere
            // would make this close something other than the plain close the developer agreed to.
            var events = !app.TryGetBool("EnableEvents", out var on) || on;
            try
            {
                app.SetBool("EnableEvents", false);
                book.Invoke("Close", false);
            }
            catch (Exception ex)
            {
                return RibbonMutation(false, "apply", display, null, null, $"Excel did not close {display}, so nothing was written: {ex.Message}", before);
            }
            finally
            {
                if (events)
                {
                    TrySetEvents(app, true);
                }
            }
        }
        finally
        {
            book.Dispose();
        }

        using (app)
        {
            Log.Info($"ribbon: closed {display} to write {path}");
            var writeError = WriteRibbonFile(path, changes);

            string? reopenError = null;
            try
            {
                using var workbooks = app!.GetObject("Workbooks");
                using var reopened = workbooks?.CallObject("Open", path);
                if (reopened is null)
                {
                    reopenError = "Excel answered nothing";
                }
            }
            catch (Exception ex)
            {
                reopenError = ex.Message.Trim();
            }

            Log.Info($"ribbon: {(writeError is null ? "wrote" : "did not write")} {path}; reopen {(reopenError is null ? "done" : "failed: " + reopenError)}");
            if (reopenError is null)
            {
                RestoreAfterReopen(display!, projectId!, panes, ribbonTabs, activeRibbon);
            }

            var after = ReadRibbonFile(projectId!, display!, path, isAddIn);
            if (writeError is not null)
            {
                return RibbonMutation(false, "apply", display, null, null,
                    $"The ribbon was not written: {writeError}"
                    + (reopenError is null ? $" {display} was opened again as it was." : $" Excel also did not open {display} again ({reopenError}): open {path} from File > Open."),
                    after);
            }

            if (reopenError is not null)
            {
                return RibbonMutation(false, "apply", display, null, null,
                    $"The ribbon was written to {path}, but Excel did not open {display} again ({reopenError}). Open it from File > Open to see the ribbon.",
                    after);
            }

            return RibbonMutation(true, "apply", display, null,
                $"Applied the ribbon to {display}: Excel saved it, closed it and opened it again with the new ribbon.", null, after);
        }
    }

    private static void TrySetEvents(DispatchObject app, bool on)
    {
        try
        {
            app.SetBool("EnableEvents", on);
        }
        catch (Exception ex)
        {
            Log.Warn($"ribbon: Application.EnableEvents could not be set back to {on}: {ex.Message}");
        }
    }

    /// <summary>
    /// Writes the file. Excel can hold it a moment after Close returns, so a sharing violation is
    /// tried again for a short while. Null when written; else why not.
    /// </summary>
    private static string? WriteRibbonFile(string path, RibbonChanges changes)
    {
        for (var attempt = 1; ; attempt++)
        {
            try
            {
                RibbonPackage.Write(path, changes);
                return null;
            }
            catch (RibbonPackageException ex)
            {
                return ex.Message;
            }
            catch (IOException ex) when (attempt < 20)
            {
                Log.Verbose($"ribbon: {path} busy ({ex.Message.Trim()}), trying again");
                Thread.Sleep(100);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException)
            {
                return ex.Message.Trim();
            }
        }
    }

    /// <summary>Puts back what the workbook had open: its module panes, then its ribbon tabs.</summary>
    /// <summary>
    /// Whether the VBE's own window is on screen. Showing a native code pane brings that window
    /// up, and xlide standalone leaves the VBE exactly as the developer left it: the module goes
    /// to xlide's surface, and to the VBE only when the VBE is open already (as ModuleRequested).
    /// </summary>
    private bool VbeWindowShown() => _frame == 0 || Win32.IsWindowVisible(_frame);

    private void RestoreAfterReopen(string display, string projectId, List<string> panes, List<string> ribbonTabs, string? activeRibbon)
    {
        try
        {
            PublishProjects();
            foreach (var pane in panes)
            {
                if (ShowModule(pane, display, native: VbeWindowShown()) is { } why)
                {
                    Log.Info($"ribbon: {pane} not reopened: {why}");
                }
            }

            foreach (var tab in ribbonTabs.Where(tab => !string.Equals(tab, activeRibbon, StringComparison.OrdinalIgnoreCase)))
            {
                OpenOrActivateNameTab(tab, projectId, RibbonFace, publish: false);
            }

            if (activeRibbon is not null)
            {
                OpenOrActivateNameTab(activeRibbon, projectId, RibbonFace, publish: false);
            }

            PublishModules();
        }
        catch (Exception ex)
        {
            Log.Warn($"ribbon: the tabs of {display} were not all reopened: {ex.Message}");
        }
    }

    private static (RibbonChanges? Changes, string? Refusal) ToChanges(RibbonApplyBody request)
    {
        var texts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, text) in request.Texts ?? [])
        {
            var kind = RibbonPackage.KindOf(name);
            if (kind is null)
            {
                return (null, $"'{name}' is not a custom UI part.");
            }

            var partName = RibbonPackage.NameOf(kind.Value);
            if (RibbonPackage.CheckText(partName, text ?? string.Empty) is { } refusal)
            {
                return (null, refusal + " Nothing was applied: fix it and apply again.");
            }

            texts[partName] = (text ?? string.Empty).ReplaceLineEndings("\r\n");
        }

        var adds = new List<RibbonImageAdd>();
        foreach (var add in request.AddImages ?? [])
        {
            byte[] bytes;
            try
            {
                bytes = Convert.FromBase64String(add.Data ?? string.Empty);
            }
            catch (FormatException)
            {
                return (null, $"The picture '{add.Id}' arrived unreadable.");
            }

            adds.Add(new RibbonImageAdd(add.Part ?? string.Empty, add.Id ?? string.Empty, add.Extension ?? string.Empty, bytes));
        }

        return (new RibbonChanges(
            texts,
            [.. (request.RemoveParts ?? []).Where(name => !string.IsNullOrWhiteSpace(name))],
            adds,
            [.. (request.RemoveImages ?? []).Select(one => new RibbonImageRef(one.Part ?? string.Empty, one.Id ?? string.Empty))],
            [.. (request.RenameImages ?? []).Select(one => new RibbonImageRef(one.Part ?? string.Empty, one.Id ?? string.Empty, one.NewId))]), null);
    }

    /// <summary>
    /// Puts the callbacks a part names into a module of the workbook: the ones no module has yet,
    /// so a callback already written is never written twice.
    /// </summary>
    private string WriteRibbonCallbacks(string? project, string body)
    {
        RibbonCallbacksBody? request;
        try
        {
            request = string.IsNullOrWhiteSpace(body) ? null : JsonSerializer.Deserialize(body, RibbonJsonContext.Default.RibbonCallbacksBody);
        }
        catch (JsonException ex)
        {
            return RibbonMutation(false, "callbacks", project, null, null, $"The page sent callbacks that could not be read: {ex.Message}", null);
        }

        var stubs = (request?.Stubs ?? [])
            .Where(stub => stub.Name is { Length: > 0 } name && VbaIdentifier().IsMatch(name) && !string.IsNullOrWhiteSpace(stub.Code))
            .GroupBy(stub => stub.Name!, StringComparer.OrdinalIgnoreCase)
            .Select(group => group.First())
            .ToList();
        if (stubs.Count == 0)
        {
            return RibbonMutation(false, "callbacks", project, null, null, "The XML names no callbacks (onAction, getLabel and the like) to write.", null);
        }

        var moduleName = string.IsNullOrWhiteSpace(request?.Module) ? RibbonCallbacksModule : request!.Module!.Trim();
        if (!VbaIdentifier().IsMatch(moduleName) || moduleName.Length > 31)
        {
            return RibbonMutation(false, "callbacks", project, null, null, $"'{moduleName}' cannot name a module.", null);
        }

        var resolved = ResolveNamesWorkbook(project);
        resolved.Book?.Dispose();
        var display = resolved.Display ?? project;

        string? projectId;
        bool made;
        string text;
        List<string> missing;
        try
        {
            using var vbProject = FindProjectByDisplayName(display);
            if (vbProject is null)
            {
                return RibbonMutation(false, "callbacks", project, null, null, $"No open project named '{display}'.", null);
            }

            if (vbProject.TryGetInt32("Protection", out var protection) && protection != 0)
            {
                return RibbonMutation(false, "callbacks", display, null, null, $"The VBA project of {display} is locked; unlock it to add the callbacks.", null);
            }

            projectId = ProjectReader.Identity(vbProject).Id;
            using var components = vbProject.GetObject("VBComponents");
            if (components is null)
            {
                return RibbonMutation(false, "callbacks", display, null, null, $"The modules of {display} could not be read.", null);
            }

            var existing = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            string? moduleText = null;
            var count = components.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                using var component = components.GetItem(i);
                using var code = component?.GetObject("CodeModule");
                if (component is null || code is null)
                {
                    continue;
                }

                var lines = code.GetInt32("CountOfLines");
                var held = lines > 0 ? code.CallToString("Lines", 1, lines) : string.Empty;
                foreach (Match match in VbaProcedure().Matches(held))
                {
                    existing.Add(match.Groups["name"].Value);
                }

                if (string.Equals(component.GetString("Name"), moduleName, StringComparison.OrdinalIgnoreCase))
                {
                    moduleText = held;
                    moduleName = component.GetString("Name") ?? moduleName;
                }
            }

            missing = [.. stubs.Where(stub => !existing.Contains(stub.Name!)).Select(stub => stub.Name!)];
            if (missing.Count == 0)
            {
                return RibbonMutation(true, "callbacks", display, null, $"Every callback the XML names is already in {display}.", null, null);
            }

            made = moduleText is null;
            if (made)
            {
                using var added = components.CallObject("Add", 1);
                if (added is null)
                {
                    return RibbonMutation(false, "callbacks", display, null, null, $"The VBA project of {display} did not take a new module (is it running?).", null);
                }

                added.SetString("Name", moduleName);
                moduleName = added.GetString("Name") ?? moduleName;
                using var code = added.GetObject("CodeModule");
                var lines = code?.GetInt32("CountOfLines") ?? 0;
                moduleText = lines > 0 ? code!.CallToString("Lines", 1, lines) : string.Empty;
            }

            var builder = new StringBuilder(moduleText!.TrimEnd());
            if (builder.Length == 0)
            {
                builder.Append("Option Explicit");
            }

            foreach (var stub in stubs.Where(stub => missing.Contains(stub.Name!, StringComparer.OrdinalIgnoreCase)))
            {
                builder.Append("\r\n\r\n").Append(stub.Code!.Trim().ReplaceLineEndings("\r\n"));
            }

            text = builder.Append("\r\n").ToString();
        }
        catch (Exception ex)
        {
            return RibbonMutation(false, "callbacks", display, null, null, $"The callbacks could not be written: {ex.Message}", null);
        }

        if (made)
        {
            ComponentsChanged();
        }

        var refusal = WriteModule(moduleName, text, projectId);
        ShowModule(moduleName, display, native: VbeWindowShown());
        var skipped = stubs.Count - missing.Count;
        Log.Info($"ribbon: wrote {missing.Count} callback(s) into {moduleName} of {display}");
        return refusal is null
            ? RibbonMutation(true, "callbacks", display, null,
                $"Added {missing.Count} callback{(missing.Count == 1 ? string.Empty : "s")} to {moduleName} in {display}: {string.Join(", ", missing)}."
                + (skipped > 0 ? $" {skipped} {(skipped == 1 ? "was" : "were")} already there." : string.Empty),
                null, null, moduleName)
            : RibbonMutation(false, "callbacks", display, null, null, $"The callbacks were not written into {moduleName}: {refusal}", null, moduleName);
    }

    [GeneratedRegex("^[A-Za-z][A-Za-z0-9_]*$")]
    private static partial Regex VbaIdentifier();

    [GeneratedRegex(@"^[ \t]*(?:(?:Public|Private|Friend)[ \t]+)?(?:Static[ \t]+)?(?:Sub|Function)[ \t]+(?<name>[A-Za-z][A-Za-z0-9_]*)", RegexOptions.Multiline | RegexOptions.IgnoreCase)]
    private static partial Regex VbaProcedure();

    private static string RibbonMutation(bool ok, string action, string? project, string? part, string? detail, string? refusal, RibbonWorkbookReply? workbook, string? module = null) =>
        JsonSerializer.Serialize(
            new RibbonMutationReply(ok, "ribbon." + action, project, part, detail, refusal, workbook, module),
            RibbonJsonContext.Default.RibbonMutationReply);
}
