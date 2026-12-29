using System.Collections.Concurrent;
using System.Text;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Core.Vba;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;

namespace Xlide.Vbe.Shim.Sync;

/// <summary>What applying a plan actually did.</summary>
/// <param name="Changed">Files written, or modules created and replaced.</param>
/// <param name="Skipped">Rows that were selected and did nothing, with the reason.</param>
/// <param name="Removed">Files deleted, or modules deleted.</param>
/// <param name="Failed">Rows that were meant to do something and could not, with the reason.</param>
internal sealed record SyncApplyResult(
    IReadOnlyList<string> Changed,
    IReadOnlyList<string> Skipped,
    IReadOnlyList<string> Removed,
    IReadOnlyList<string> Failed
);

/// <summary>
/// The half of import/export that touches the editor and the disk.
///
/// The planning is in <see cref="ModuleSync"/> and has no idea either exists, which is what lets
/// the dialog and the xlide api ask the same question and get the same answer. This half reads what
/// the project holds, reads what the folder holds, and carries out the rows a caller selected.
///
/// ENCODING is the trap in all of this, and the reason the source is assembled rather than copied.
/// The editor's own Export writes the file in the machine's ANSI code page, so a module holding
/// Japanese or Cyrillic comes back as nonsense on a machine whose code page cannot spell it, and
/// the companion editor writes UTF-8. Rather than convert between them and hope:
///
///   - The HEADER (VERSION, BEGIN/END, the Attribute lines) comes from a temporary Export. It is
///     the only way to learn VB_PredeclaredId, VB_Exposed and VB_Base, and it is ASCII, so it is
///     read as Latin-1, which cannot fail and leaves every byte alone.
///   - The BODY comes from the code module over COM, as a string. COM carries text as UTF-16, so
///     there is no code page in the path at all and nothing to lose.
///   - The two are spliced, and the name in the header is rewritten from the name the editor gave
///     us, so a module named in a script the code page cannot spell still names itself correctly.
///
/// The same reasoning runs backwards on import: a new module is created by importing a header-only
/// file, which gets the kind and the attributes exactly right, and the body is then written through
/// COM. Nothing non-ASCII is ever handed to the editor through a file.
/// </summary>
internal static class ModuleSyncService
{
    /// <summary>How the shim writes a module's text, which is the path that also tells the surface
    /// and the analyzer about it. Import uses it so an imported module lands everywhere at once.
    ///
    /// Null when the module took it. Anything else is what the editor said, and a row that gets one
    /// is a row that FAILED, however tidily it was asked for.</summary>
    internal delegate string? WriteModuleText(string component, string text, string? projectId);

    /// <summary>Files are written as UTF-8 with no mark, which is what the companion editor writes.</summary>
    private static readonly UTF8Encoding FileEncoding = new(encoderShouldEmitUTF8Identifier: false);

    /// <summary>
    /// Cached full exported source (header + member-level attributes merged with UTF-16 body) keyed
    /// by project, module, and kind, avoiding a temporary file Export round-trip per module when
    /// the module body and attributes have not changed.
    /// </summary>
    private static readonly ConcurrentDictionary<(string ProjectKey, string ModuleName, string Kind), (
        string Body,
        string FullSource
    )> ExportedHeaderCache = new();

    public static void InvalidateExportedHeaders(string? projectKey = null, string? moduleName = null)
    {
        if (string.IsNullOrEmpty(projectKey) && string.IsNullOrEmpty(moduleName))
        {
            ExportedHeaderCache.Clear();
            return;
        }

        var normalizedProject = projectKey?.ToLowerInvariant();
        var normalizedModule = moduleName?.ToLowerInvariant();

        foreach (var key in ExportedHeaderCache.Keys)
        {
            var projectMatches = normalizedProject is null
                || string.Equals(key.ProjectKey, normalizedProject, StringComparison.Ordinal);
            var moduleMatches = normalizedModule is null
                || string.Equals(key.ModuleName, normalizedModule, StringComparison.Ordinal);

            if (projectMatches && moduleMatches)
            {
                ExportedHeaderCache.TryRemove(key, out _);
            }
        }
    }

    /// <summary>Drops cached exported headers for projects that are no longer open.</summary>
    public static void PruneExportedHeaders(IReadOnlyCollection<string> liveProjectIds)
    {
        if (ExportedHeaderCache.IsEmpty)
        {
            return;
        }

        var live = new HashSet<string>(liveProjectIds.Select(id => id.ToLowerInvariant()), StringComparer.Ordinal);

        foreach (var key in ExportedHeaderCache.Keys)
        {
            if (!live.Contains(key.ProjectKey))
            {
                ExportedHeaderCache.TryRemove(key, out _);
            }
        }
    }

    private static string HeaderProjectKey(DispatchObject project, string? explicitKey)
    {
        if (!string.IsNullOrEmpty(explicitKey))
        {
            return explicitKey.ToLowerInvariant();
        }

        var saved = ProjectReader.SavedPathOf(project);
        return (saved is { Length: > 0 } ? saved : project.GetString("Name") ?? string.Empty).ToLowerInvariant();
    }

    /// <summary>Reads every module of a project, with the full text a file needs - and for a
    /// UserForm, its DESIGN as markup, which is the half of a form that code alone cannot carry.
    /// The inventory is optional: without it the walk is the code-only one it always was.</summary>
    public static List<LiveModule> ReadLiveModules(
        DispatchObject project,
        ControlDefaults? defaults = null,
        string? projectCacheKey = null,
        IReadOnlySet<string>? formDesignsOnlyFor = null,
        Func<string, string?>? pendingBodyOverlay = null
    )
    {
        var modules = new List<LiveModule>();

        using var components = project.GetObject("VBComponents");

        if (components is null)
        {
            return modules;
        }

        var cacheKey = HeaderProjectKey(project, projectCacheKey);
        var count = components.GetInt32("Count");

        for (var i = 1; i <= count; i++)
        {
            using var component = components.GetItem(i);

            if (component is null)
            {
                continue;
            }

            var name = component.GetString("Name");

            if (string.IsNullOrEmpty(name) || TestRunService.IsEphemeralGeneratedModule(name))
            {
                continue;
            }

            var kind = ProjectReader.TypeName(component.GetInt32("Type"));
            var body = pendingBodyOverlay?.Invoke(name) ?? ProjectReader.ReadSource(component) ?? string.Empty;

            // The design rides beside the code for a form, and only for a form. The projection is
            // the product's own - the same text the designer tab holds - so a file written here
            // and a document edited there are the same thing.
            string? design = null;
            string? designReason = null;

            if (
                string.Equals(kind, "userform", StringComparison.OrdinalIgnoreCase)
                && (formDesignsOnlyFor is null || formDesignsOnlyFor.Contains(name))
            )
            {
                try
                {
                    design = FormDesignService.MarkupOf(component, name, out designReason, defaults);
                }

                catch (Exception ex)
                {
                    designReason = ex.Message.Trim();
                    Log.Info($"sync: {name}'s design could not be projected ({ex.GetType().Name})");
                }

                Log.Info(
                    $"sync: {name} is a form; its design is "
                        + (design is null ? "not available" : $"{design.Length} char(s)")
                );
            }

            modules.Add(
                new LiveModule(name, kind, FullSourceFor(component, cacheKey, name, kind, body), design, designReason)
            );
        }

        return modules;
    }

    /// <summary>Reads the module files a folder holds. A file that will not read is reported, not dropped.</summary>
    public static List<RepoFile> ReadFolder(string folder, bool recursive = false)
    {
        if (!Directory.Exists(folder))
        {
            return [];
        }

        // READ AT ONCE, in a fixed order.
        //
        // A folder holds one file per module and each read waits on the disk rather than on the
        // processor, so reading them one after another spends the whole wait N times. Ordered so
        // the plan reads the same twice running - the rows are sorted by status afterwards, and
        // the order within a status is this one.
        //
        // A file that will not read becomes a row saying so rather than an exception: one locked
        // file must not cost the developer the other twenty.
        var relativePaths = EnumerateModuleRelativePaths(folder, recursive);

        return relativePaths
            .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
            .AsParallel()
            .AsOrdered()
            .Select(
                relPath =>
                {
                    // A SIDECAR IS LISTED AND NEVER READ. It is a form's controls in binary, and the
                    // planner's only question about it is whether it is there - a form's pair has to
                    // be whole before an import can create the form. Reading it as text would hand
                    // the plan a megabyte of mojibake to diff.
                    if (ModuleSync.IsSidecarFileName(relPath))
                    {
                        return new RepoFile(relPath, string.Empty);
                    }

                    try
                    {
                        var diskPath = Path.Combine(folder, relPath.Replace('/', Path.DirectorySeparatorChar));
                        var ansi = AnsiText.For((int)Interop.Win32.GetACP());
                        return new RepoFile(relPath, AnsiText.ReadText(diskPath, ansi));
                    }

                    catch (Exception ex)
                    {
                        return new RepoFile(relPath, string.Empty, ex.Message);
                    }
                }
            )
            .ToList();
    }

    private static List<string> EnumerateModuleRelativePaths(string rootFolder, bool recursive)
    {
        var results = new List<string>();
        var pending = new Stack<(string Dir, string Prefix)>();
        pending.Push((rootFolder, string.Empty));

        while (pending.Count > 0)
        {
            var (dir, prefix) = pending.Pop();
            IEnumerable<string> files;

            try
            {
                files = Directory.EnumerateFiles(dir);
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Log.Warn($"sync: could not list files in {dir} ({ex.Message})");
                continue;
            }

            foreach (var fullPath in files)
            {
                var name = Path.GetFileName(fullPath);

                if (string.IsNullOrEmpty(name))
                {
                    continue;
                }

                if (
                    ModuleSync.IsModuleFileName(name)
                    || ModuleSync.IsDesignFileName(name)
                    || ModuleSync.IsSidecarFileName(name)
                )
                {
                    results.Add(prefix.Length == 0 ? name : $"{prefix}/{name}");
                }
            }

            if (!recursive)
            {
                continue;
            }

            IEnumerable<string> subdirs;

            try
            {
                subdirs = Directory.EnumerateDirectories(dir);
            }

            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Log.Warn($"sync: could not list subdirectories in {dir} ({ex.Message})");
                continue;
            }

            foreach (var subdir in subdirs)
            {
                var dirName = Path.GetFileName(subdir);

                if (string.IsNullOrEmpty(dirName) || ModuleSync.SkippedScanDirectories.Contains(dirName))
                {
                    continue;
                }

                try
                {
                    // Skip actual symlinks and junctions (avoiding cycles or escaping the sync folder)
                    // without skipping OneDrive Files On-Demand cloud placeholder directories.
                    if (new DirectoryInfo(subdir).LinkTarget is not null)
                    {
                        continue;
                    }
                }

                catch (Exception)
                {
                    continue;
                }

                pending.Push((subdir, prefix.Length == 0 ? dirName : $"{prefix}/{dirName}"));
            }
        }

        return results;
    }

    /// <summary>
    /// Carries out the rows a caller selected, and says what happened to each.
    ///
    /// HELD AGAINST THE FOLDER FOR THE WHOLE APPLY. Each file is written atomically, so nobody has
    /// ever read half a module, and that is a different guarantee from the one needed here: two
    /// Excels exporting the same project to one folder each work out a plan, and each plan's
    /// deletions are computed from the modules THAT instance holds. Interleave them and the second
    /// instance deletes files the first has just written, every step of it individually correct.
    ///
    /// The lock is a file in the target folder rather than anything machine-wide, because the
    /// folder is what is being contended: two instances exporting different projects to different
    /// folders have nothing to say to each other and should not wait on one another.
    /// </summary>
    public static SyncApplyResult Apply(
        DispatchObject project,
        SyncPlan plan,
        IReadOnlySet<string> selected,
        WriteModuleText write,
        bool adjustFolderAnnotations = false
    )
    {
        using var folderLock = FolderLock.Take(plan.Folder);

        if (folderLock.HeldByAnother)
        {
            return new SyncApplyResult([], [], [], [folderLock.Complaint!]);
        }

        var changed = new List<string>();
        var skipped = new List<string>();
        var removed = new List<string>();
        var failed = new List<string>();
        var deletedFiles = new List<string>();

        foreach (var rawItem in plan.Items.Where(item => selected.Contains(item.Id)))
        {
            var item = adjustFolderAnnotations
                && plan.Direction == SyncDirection.Import
                && rawItem.FolderAnnotationMismatch
                && !rawItem.IsDesign
                ? rawItem with { PayloadSource = FolderAnnotation.Set(rawItem.PayloadSource, rawItem.DiskFolder) }
                : rawItem;

            try
            {
                switch (item.Status)
                {
                    case SyncStatus.Unchanged:
                        skipped.Add($"{item.FileName} (already the same)");
                        break;

                    case SyncStatus.SkippingImport:
                        skipped.Add($"{item.FileName} (a {item.ModuleKind} cannot be created from a file)");
                        break;

                    case SyncStatus.ReadError:
                        skipped.Add($"{item.FileName} ({item.Warning})");
                        break;

                    case SyncStatus.WillRemove when plan.Direction == SyncDirection.Export:
                        if (DeleteFile(plan.Folder, item.FileName))
                        {
                            removed.Add(item.FileName);
                            deletedFiles.Add(item.FileName);
                        }

                        else
                        {
                            skipped.Add($"{item.FileName} (already gone)");
                        }

                        break;

                    case SyncStatus.WillRemove:
                        RemoveComponent(project, item.ModuleName);
                        removed.Add(item.ModuleName);
                        DoubtSavedHeader(plan.ProjectId, item.ModuleName);
                        InvalidateExportedHeaders(plan.ProjectId, item.ModuleName);
                        break;

                    // IMPORT COUNTS A ROW CHANGED ONLY IF THE MODULE TOOK IT.
                    //
                    // The write's complaint used to be discarded here, so a module the editor
                    // refused was reported to the developer as imported. That is the worst place in
                    // the product for a false success: they came here to move code between a
                    // repository and a workbook, and the whole point is knowing which end has what.
                    // The complaint is added as it stands: the writer already names the module it
                    // is about, and wrapping it in the name again reads as two different things
                    // went wrong. Only the exception path below adds a name, because an exception
                    // message has none.
                    case SyncStatus.WillCreate when plan.Direction == SyncDirection.Import:
                        if (CreateComponent(project, item, write, plan.ProjectId, plan.Folder) is { } createRefused)
                        {
                            failed.Add(createRefused);
                        }

                        else
                        {
                            changed.Add(item.ModuleName);
                            DoubtSavedHeader(plan.ProjectId, item.ModuleName);
                            InvalidateExportedHeaders(plan.ProjectId, item.ModuleName);
                        }

                        break;

                    // A DESIGN goes through the markup apply, not through a module write: the file
                    // is xlide's own text for the form's controls, and the apply that lands it is
                    // the same name-keyed diff the designer tab's Ctrl+S makes. A document that
                    // does not parse changes nothing and says which line stopped it.
                    case SyncStatus.WillUpdate when item.IsDesign:
                        {
                            using var designComponents = project.GetObject("VBComponents");
                            using var form = designComponents is null
                                ? null
                                : FindComponent(designComponents, item.ModuleName);

                            if (form is null)
                            {
                                failed.Add($"{item.FileName} (no form named {item.ModuleName})");
                                break;
                            }

                            var outcome = FormDesignService.ApplyMarkup(form, item.ModuleName, item.PayloadSource);

                            if (outcome.Ok)
                            {
                                changed.Add(
                                    $"{item.ModuleName} (design: +{outcome.Added.Count} "
                                        + $"-{outcome.Removed.Count}, {outcome.Set} set)"
                                );
                            }

                            else
                            {
                                failed.Add($"{item.FileName} ({outcome.Refused ?? "the design was refused"})");
                            }

                            break;
                        }

                    case SyncStatus.WillUpdate:
                        if (UpdateComponent(project, item, write, plan.ProjectId) is { } updateRefused)
                        {
                            failed.Add(updateRefused);
                        }

                        else
                        {
                            changed.Add(item.ModuleName);
                            DoubtSavedHeader(plan.ProjectId, item.ModuleName);
                            InvalidateExportedHeaders(plan.ProjectId, item.ModuleName);
                        }

                        break;

                    // A FORM IS EXPORTED BY THE VBE, not assembled here. Its controls live in a
                    // binary sidecar that only the exporter writes, and the .frm names that file -
                    // so a form written from spliced text names a sidecar that does not exist.
                    // The encoding compromise the rest of this class exists to avoid is accepted
                    // for a form deliberately: the .frm and its .frx must agree byte for byte, and
                    // only the exporter can promise that.
                    case SyncStatus.WillCreate when IsFormCode(item):
                    case SyncStatus.WillWrite when IsFormCode(item):
                        {
                            using var formComponents = project.GetObject("VBComponents");
                            using var form = formComponents is null
                                ? null
                                : FindComponent(formComponents, item.ModuleName);

                            if (form is null)
                            {
                                failed.Add($"{item.FileName} (no form named {item.ModuleName})");
                                break;
                            }

                            if (!IsInsideFolder(plan.Folder, item.FileName))
                            {
                                failed.Add($"{item.FileName} (path outside sync folder)");
                                break;
                            }

                            var destination = Path.Combine(
                                plan.Folder,
                                item.FileName.Replace('/', Path.DirectorySeparatorChar)
                            );
                            var destinationDir = Path.GetDirectoryName(destination);

                            if (!string.IsNullOrEmpty(destinationDir))
                            {
                                Directory.CreateDirectory(destinationDir);
                            }

                            form.Invoke("Export", destination);
                            changed.Add(item.FileName);

                            // The sidecar is written beside it by the exporter, under the same name.
                            var sidecar = Path.ChangeExtension(item.FileName, ".frx");

                            if (
                                File.Exists(
                                    Path.Combine(plan.Folder, sidecar.Replace('/', Path.DirectorySeparatorChar))
                                )
                            )
                            {
                                changed.Add(sidecar);
                            }

                            break;
                        }

                    case SyncStatus.WillCreate:
                    case SyncStatus.WillWrite:
                        WriteFile(plan.Folder, item.FileName, item.PayloadSource);
                        changed.Add(item.FileName);
                        break;

                    default:
                        skipped.Add(item.FileName);
                        break;
                }
            }

            catch (Exception ex)
            {
                Log.Error($"sync: {item.Id} could not be applied", ex);
                failed.Add($"{item.FileName} ({ex.Message})");
            }
        }

        if (
            plan.Direction == SyncDirection.Export
            && plan.ExportMode == ExportMode.TrueUp
            && plan.FolderLayout == FolderLayout.Folders
            && deletedFiles.Count > 0
        )
        {
            PruneEmptySubdirectories(plan.Folder, deletedFiles);
        }

        return new SyncApplyResult(changed, skipped, removed, failed);
    }

    /// <summary>
    /// A path is only allowed to name a file inside the folder the plan is about (at the root
    /// or inside safe nested subdirectories). Rooted paths, traversal segments ('.' / '..'),
    /// and any resolved path outside the root folder are rejected.
    /// </summary>
    internal static bool IsInsideFolder(string folder, string fileName)
    {
        if (string.IsNullOrWhiteSpace(fileName) || Path.IsPathRooted(fileName))
        {
            return false;
        }

        var segments = fileName.Split(['/', '\\']);

        if (segments.Length == 0)
        {
            return false;
        }

        foreach (var segment in segments)
        {
            if (segment.Length == 0 || segment is "." or "..")
            {
                return false;
            }
        }

        var root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(folder));
        var rootWithSep = Path.EndsInDirectorySeparator(root) ? root : root + Path.DirectorySeparatorChar;
        var target = Path.GetFullPath(Path.Combine(root, fileName.Replace('/', Path.DirectorySeparatorChar)));
        return target.StartsWith(rootWithSep, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Removes empty subdirectories left behind after trueUp export deletes moved or stale files,
    /// walking upward from each deleted file's parent and never removing the export root itself.
    /// </summary>
    internal static void PruneEmptySubdirectories(string rootFolder, IEnumerable<string> deletedRelativePaths)
    {
        var root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(rootFolder));
        var rootWithSep = Path.EndsInDirectorySeparator(root) ? root : root + Path.DirectorySeparatorChar;
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var relPath in deletedRelativePaths)
        {
            if (!IsInsideFolder(root, relPath))
            {
                continue;
            }

            var fullFile = Path.GetFullPath(Path.Combine(root, relPath.Replace('/', Path.DirectorySeparatorChar)));
            var dir = Path.GetDirectoryName(fullFile);

            while (
                !string.IsNullOrEmpty(dir)
                && !string.Equals(dir, root, StringComparison.OrdinalIgnoreCase)
                && dir.StartsWith(rootWithSep, StringComparison.OrdinalIgnoreCase)
            )
            {
                if (!visited.Add(dir))
                {
                    // Another deleted file may have cleared a sibling subdirectory, so keep walking up.
                }

                try
                {
                    if (
                        !Directory.Exists(dir)
                        || Directory
                            .EnumerateFileSystemEntries(dir)
                            .Any()
                    )
                    {
                        break;
                    }

                    Directory.Delete(dir, recursive: false);
                }

                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    break;
                }

                dir = Path.GetDirectoryName(dir);
            }
        }
    }

    /// <summary>
    /// The complete exported source for a module: every module-level and member-level Attribute
    /// line from the editor's own Export merged with the lossless UTF-16 body COM gave us.
    ///
    /// Standard, class, and document modules all carry attributes the object model cannot read
    /// (module VB_Description, member VB_Description, VB_VarDescription, VB_UserMemId,
    /// VB_PredeclaredId, VB_Exposed, VB_Base), so every kind exports through the same merge and
    /// caches by body text until the body or attributes change.
    /// </summary>
    private static string FullSourceFor(
        DispatchObject component,
        string projectCacheKey,
        string name,
        string kind,
        string body
    )
    {
        if (projectCacheKey.Length > 0)
        {
            var key = (projectCacheKey, name.ToLowerInvariant(), kind);

            if (
                ExportedHeaderCache.TryGetValue(key, out var cached)
                && string.Equals(cached.Body, body, StringComparison.Ordinal)
            )
            {
                return cached.FullSource;
            }

            var merged = ExportedFullSource(component, name, kind, body, out var succeeded);

            if (succeeded)
            {
                ExportedHeaderCache[key] = (body, merged);
            }

            return merged;
        }

        return ExportedFullSource(component, name, kind, body, out _);
    }

    /// <summary>
    /// Exports a single component directly to a user-chosen file path. When the destination ends in
    /// <c>.txt</c>, writes clean UTF-8 (no BOM) VBA code suitable for plain-text tools and AI chat
    /// attachments (#453). Otherwise UserForms use VBE's native Export so the binary <c>.frx</c>
    /// designer sidecar is written beside the <c>.frm</c>, and standard, class, and document modules
    /// merge all module/member attributes with the lossless UTF-16 code body.
    /// </summary>
    internal static void ExportComponentToFile(
        DispatchObject component,
        string name,
        int componentType,
        string destinationPath,
        string? bodyOverride = null
    )
    {
        var dir = Path.GetDirectoryName(destinationPath);

        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        if (string.Equals(Path.GetExtension(destinationPath), ".txt", StringComparison.OrdinalIgnoreCase))
        {
            var code = bodyOverride ?? Engine.ProjectReader.ReadSource(component) ?? string.Empty;
            var normalized = code
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Replace('\r', '\n')
                .Replace("\n", "\r\n", StringComparison.Ordinal);
            var textPartial = Path.Combine(
                string.IsNullOrEmpty(dir) ? "." : dir,
                $".{Path.GetFileName(destinationPath)}.xlide-partial"
            );

            try
            {
                File.WriteAllText(textPartial, normalized, FileEncoding);
                File.Move(textPartial, destinationPath, overwrite: true);
            }

            catch
            {
                TryDelete(textPartial);
                throw;
            }

            return;
        }

        if (componentType == 3)
        {
            component.Invoke("Export", destinationPath);
            return;
        }

        var body = string.Empty;

        if (bodyOverride is not null)
        {
            body = bodyOverride;
        }

        else
        {
            using var codeModule = component.GetObject("CodeModule");

            if (codeModule is not null)
            {
                var count = codeModule.GetInt32("CountOfLines");

                if (count > 0)
                {
                    body = codeModule.GetStringIndexed("Lines", 1, count) ?? string.Empty;
                }
            }
        }

        var kind = componentType is 2 or 100 ? "class" : "standard";
        var source = ExportedFullSource(component, name, kind, body, out _);
        var partial = Path.Combine(
            string.IsNullOrEmpty(dir) ? "." : dir,
            $".{Path.GetFileName(destinationPath)}.xlide-partial"
        );

        try
        {
            File.WriteAllText(partial, source, FileEncoding);
            File.Move(partial, destinationPath, overwrite: true);
        }

        catch
        {
            TryDelete(partial);
            throw;
        }
    }

    private static string ExportedFullSource(
        DispatchObject component,
        string name,
        string kind,
        string body,
        out bool succeeded
    )
    {
        succeeded = false;
        // Export into a unique temp subdirectory under the real module filename so VBE writes
        // OleObjectBlob = "<ModuleName>.frx":0000 rather than a random temp GUID.
        var tempDir = Path.Combine(Path.GetTempPath(), $"xlide-sync-{Guid.NewGuid():N}");
        var temporary = Path.Combine(tempDir, ModuleSync.FileNameFor(name, kind));

        try
        {
            Directory.CreateDirectory(tempDir);
            component.Invoke("Export", temporary);
            var exported = File.ReadAllText(temporary, AnsiText.For((int)Interop.Win32.GetACP()));
            var merged = ModuleSync.MergeExportedWithBody(exported, body, name);
            succeeded = true;
            return merged;
        }

        catch (Exception ex)
        {
            Log.Warn($"sync: {name} would not export its attributes ({ex.Message}); writing a plain header");
            var fallback = new StringBuilder(name.Length + body.Length + 32);
            fallback.Append($"Attribute VB_Name = \"{name}\"\r\n");
            fallback.Append(body);

            if (body.Length > 0 && !body.EndsWith('\n'))
            {
                fallback.Append("\r\n");
            }

            return fallback.ToString();
        }

        finally
        {
            TryDelete(temporary);
            TryDelete(Path.ChangeExtension(temporary, ".frx"));

            try
            {
                Directory.Delete(tempDir, recursive: true);
            }

            catch { }
        }
    }

    /// <summary>
    /// Writes an exported file so it is either the old one or the new one, never half of either.
    ///
    /// WriteAllText truncates and then fills, so between those two there is a file on disk with
    /// the developer's name on it and nothing in it. Anything reading the folder in that window
    /// reads a truncated module: the companion editor watching the folder, a build, a git status,
    /// another Excel importing from the same folder - which is the case this side has no lock for.
    /// A crash or a full disk leaves the same wreckage permanently.
    ///
    /// So the content goes to a temporary file beside it and is then moved over the top, which the
    /// file system does as one step.
    ///
    /// Move rather than Replace, though Replace would keep the destination's attributes. Replace
    /// is the fussier call - it fails outright on some network and non-NTFS volumes - and an
    /// export folder is exactly the kind of place that is sometimes a share. A moved-in file
    /// inherits the folder's permissions, which is what every file this writes for the first time
    /// already gets.
    ///
    /// The temporary file is named after the one it will become, so a stray left by a process that
    /// died mid-write is obviously ours and obviously junk. It sits in the SAME folder on purpose:
    /// an atomic move needs one volume, and the system temp folder is regularly a different one.
    /// Nothing reads it as a module either way, because it is neither a .bas nor a .cls.
    /// </summary>
    private static void WriteFile(string folder, string fileName, string source)
    {
        if (!IsInsideFolder(folder, fileName))
        {
            throw new InvalidOperationException($"'{fileName}' does not name a file in this folder.");
        }

        var path = Path.Combine(folder, fileName.Replace('/', Path.DirectorySeparatorChar));
        var dir = Path.GetDirectoryName(path) ?? folder;
        Directory.CreateDirectory(dir);
        var partial = Path.Combine(dir, $".{Path.GetFileName(path)}.xlide-partial");

        try
        {
            File.WriteAllText(partial, source, FileEncoding);
            File.Move(partial, path, overwrite: true);
        }

        catch
        {
            TryDelete(partial);
            throw;
        }
    }

    private static bool DeleteFile(string folder, string fileName)
    {
        if (!IsInsideFolder(folder, fileName))
        {
            throw new InvalidOperationException($"'{fileName}' does not name a file in this folder.");
        }

        var path = Path.Combine(folder, fileName.Replace('/', Path.DirectorySeparatorChar));

        if (!File.Exists(path))
        {
            return false;
        }

        File.Delete(path);
        return true;
    }

    /// <summary>
    /// Creates a module from a file and then writes its body.
    ///
    /// Only the header is imported. Importing the whole file would be simpler and would be wrong:
    /// the editor reads an imported file in the machine's code page, so any character the code page
    /// cannot spell would arrive mangled, and the file this product writes is UTF-8. The header is
    /// ASCII, so importing it is safe, and it is what carries the kind and the attributes.
    ///
    /// Null when the module is there with its body in it. Anything else is the editor's complaint
    /// about the body, and the module exists but is empty - which the caller reports rather than
    /// counting as an import.
    /// </summary>
    private static string? CreateComponent(
        DispatchObject project,
        SyncItem item,
        WriteModuleText write,
        string projectId,
        string folder
    )
    {
        using var components = project.GetObject("VBComponents")
            ?? throw new InvalidOperationException("the project would not list its components");

        // A FORM IS CREATED FROM ITS PAIR, whole, and it is the one create that imports the file
        // rather than a header made from it.
        if (ModuleSync.IsFormText(item.PayloadSource))
        {
            return CreateFormFromPair(components, item, folder);
        }

        var body = ModuleSync.BodyForImport(item.PayloadSource);
        var importFullStructure = HasBodyAttributeLines(item.PayloadSource)
            && Core.Editor.ModuleText.FirstLineTooLong(body) is null
                && Core.Editor.LineDiff.CountLines(body) <= Core.Editor.ModuleText.MostLines;

        var ansi = AnsiText.For((int)Interop.Win32.GetACP());
        var ext = HasClassHeader(item.PayloadSource)
            || string.Equals(item.ModuleKind, "class", StringComparison.OrdinalIgnoreCase)
            ? ".cls"
            : ".bas";
        var sanitizedAny = false;
        var importText = importFullStructure
            ? BuildAnsiImportableSource(item.PayloadSource, item.ModuleName, ansi, out sanitizedAny)
            : $"{HeaderOf(item.PayloadSource, item.ModuleName)}\r\n";

        var stagingDir = Path.Combine(Path.GetTempPath(), $"xlide-sync-{Guid.NewGuid():N}");
        var temporary = Path.Combine(stagingDir, $"{item.ModuleName}{ext}");

        try
        {
            Directory.CreateDirectory(stagingDir);
            // The editor reads an import in the system's ANSI page; non-round-tripping code characters
            // are sanitized to '?' placeholders first and restored as UTF-16 lines after Import.
            File.WriteAllText(temporary, importText, ansi);
            components.Invoke("Import", temporary);
        }

        finally
        {
            TryDelete(temporary);
            TryDeleteFolder(stagingDir);
        }

        // Import names the module from its VB_Name attribute, and appends a number when something
        // already answers to that name. Nothing should, because a row only creates what the plan
        // found missing, but a rename between the plan and the apply is possible and silently
        // ending up with Module1 is not an outcome worth allowing.
        using var made = FindComponent(components, item.ModuleName);

        if (made is null)
        {
            throw new InvalidOperationException(
                $"the editor imported {item.FileName} but no module named {item.ModuleName} appeared"
            );
        }

        if (importFullStructure && sanitizedAny)
        {
            RestoreUnicodeCodeLines(made, body);
        }

        if (body.Length == 0)
        {
            return null;
        }

        var textForWrite = body;

        if (importFullStructure)
        {
            var afterImport = Engine.ProjectReader.ReadSource(made) ?? string.Empty;

            if (Core.Editor.ModuleText.FirstCharacterLost(body, afterImport) is null)
            {
                textForWrite = afterImport;
            }
        }

        if (write(item.ModuleName, textForWrite, projectId) is not { } refused)
        {
            return null;
        }

        // Take the newly imported module away again on refusal: a row reported failed should leave
        // the project as it found it.
        try
        {
            components.InvokeWithObject("Remove", made);
        }

        catch (Exception ex)
        {
            Log.Warn(
                $"sync: {item.ModuleName} was created, its body was refused, and the imported"
                    + $" module could not be taken away again ({ex.Message})"
            );
            return $"{refused} An imported {item.ModuleName} was left in the project.";
        }

        return refused;
    }

    /// <summary>
    /// Creates a FORM from the pair the VBE's own exporter wrote: the header text, and the binary
    /// sidecar it names. This is the whole reason import can make a form at all - the sidecar
    /// carries the controls, and nothing this side can build one from text.
    ///
    /// THROUGH A TEMPORARY COPY, for two reasons that both matter. The importer decides what to
    /// make from the file's EXTENSION, and the shared planner writes a form's code as `.cls`
    /// (xlide_vscode#21) - imported under that name it becomes a class module holding a form's
    /// header, which is not a form and cannot be undone into one. And the sidecar has to sit
    /// beside it under exactly the name the `OleObjectBlob` line spells, which a copy can promise
    /// and a developer's folder cannot.
    ///
    /// The encoding compromise the rest of this class avoids is accepted here for the reason the
    /// EXPORT accepts it: the pair must agree byte for byte, so the bytes are copied rather than
    /// the text.
    /// </summary>
    private static string? CreateFormFromPair(DispatchObject components, SyncItem item, string folder)
    {
        if (!IsInsideFolder(folder, item.FileName))
        {
            return $"{item.FileName} does not name a file in this folder";
        }

        var source = Path.Combine(folder, item.FileName.Replace('/', Path.DirectorySeparatorChar));

        if (!File.Exists(source))
        {
            return $"{item.FileName} is not in the folder any more";
        }

        var staging = Path.Combine(Path.GetTempPath(), $"xlide-import-{Guid.NewGuid():N}");
        Directory.CreateDirectory(staging);
        var sanitizedAny = false;
        string? decodedFormText = null;

        try
        {
            var imported = Path.Combine(staging, $"{item.ModuleName}.frm");
            var ansi = AnsiText.For((int)Interop.Win32.GetACP());
            var rawBytes = File.ReadAllBytes(source);
            var decoded = AnsiText.DecodeUtf8OrAnsi(rawBytes, ansi, out var wasUnicode);

            if (wasUnicode)
            {
                // A UTF-8/UTF-16 .frm file (e.g. edited in VS Code or pulled from Git) must be
                // converted to the machine's active Windows ANSI code page before VBComponents.Import,
                // because VBE always decodes imported files as ANSI rather than UTF-8.
                decodedFormText = decoded;
                var importText = BuildAnsiImportableSource(decoded, item.ModuleName, ansi, out sanitizedAny);
                File.WriteAllText(imported, importText, ansi);
            }

            else
            {
                File.Copy(source, imported);
            }

            if (ModuleSync.SidecarNamedBy(item.PayloadSource) is { Length: > 0 } named)
            {
                var sidecarRel = ModuleSync.SiblingRelativePath(item.FileName, Path.GetFileName(named));

                if (!IsInsideFolder(folder, sidecarRel))
                {
                    return $"{item.FileName} names {named}, which is outside the folder";
                }

                var sidecar = Path.Combine(folder, sidecarRel.Replace('/', Path.DirectorySeparatorChar));

                if (!File.Exists(sidecar))
                {
                    return $"{item.FileName} names {named}, which is not in the folder";
                }

                File.Copy(sidecar, Path.Combine(staging, Path.GetFileName(named)));
            }

            components.Invoke("Import", imported);
        }

        catch (Exception why)
        {
            // THE IMPORTER'S OWN LOG IS THE ONLY EXPLANATION IT GIVES. "Errors during load" names
            // a `.log` file it writes beside the module - and that file is in the staging folder
            // this method is about to delete, so the reason would die with it (2026-08-16, where
            // it took a second run to find out that a pair whose `Begin` line and `VB_Name`
            // disagree is refused). Whatever it says is carried out with the refusal.
            var log = Path.Combine(staging, $"{item.ModuleName}.log");
            var said = File.Exists(log) ? ReadLogQuietly(log) : null;
            return said is { Length: > 0 }
                ? $"{item.FileName} ({why.Message.Trim()}) - the editor's log says: {said}"
                : $"{item.FileName} ({why.Message.Trim()})";
        }

        finally
        {
            TryDeleteFolder(staging);
        }

        // Import takes the name from VB_Name and appends a number when something already answers
        // to it. Nothing should - a create row is a row the plan found missing - but a form named
        // UserForm1 arriving where EntryForm was asked for is a silent wrong outcome, not an
        // import, so it is reported and taken back out.
        using var made = FindComponent(components, item.ModuleName);

        if (made is null)
        {
            return $"the editor imported {item.FileName} but no form named {item.ModuleName} appeared";
        }

        if (sanitizedAny && decodedFormText is not null)
        {
            RestoreUnicodeCodeLines(made, ModuleSync.BodyForImport(decodedFormText));
        }

        FormDesignService.KeepDesignerDown(made);
        return null;
    }

    /// <summary>The importer's log as one line, short enough to stand in a refusal. Its own
    /// failure is nothing: a missing explanation is what this method exists to improve on.</summary>
    private static string? ReadLogQuietly(string path)
    {
        try
        {
            var ansi = AnsiText.For((int)Interop.Win32.GetACP());
            var text = AnsiText.ReadText(path, ansi);
            var lines = ModuleSync
                .NormaliseEol(text)
                .Split('\n')
                .Select(line => line.Trim())
                .Where(line => line.Length > 0)
                .Take(4);
            return string.Join(" / ", lines);
        }

        catch (Exception ex)
        {
            Log.Warn($"sync: the editor's import log could not be read ({ex.Message})");
            return null;
        }
    }

    private static void TryDeleteFolder(string folder)
    {
        try
        {
            if (Directory.Exists(folder))
            {
                Directory.Delete(folder, recursive: true);
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"sync: the import staging folder could not be removed ({ex.Message})");
        }
    }

    /// <summary>
    /// Tells the saved-header reader that this module is no longer the one the file describes.
    ///
    /// The analyzer learns a class module's `VB_PredeclaredId` from the document already saved on
    /// disk, because a code pane never shows it. Import is the only thing that can put a module
    /// carrying it into a project - the editor's own New Class Module always writes False - so a
    /// name this run creates or removes must answer UNKNOWN until a save makes the file true
    /// again, rather than answering about a module that has been replaced.
    ///
    /// The project id IS the document's path for a saved project, which is the only kind that has
    /// a saved header to be wrong about; an unsaved project's id matches nothing and the call is
    /// a no-op, which is correct.
    /// </summary>
    private static void DoubtSavedHeader(string? projectId, string moduleName) =>
        Xlide.Vbe.Core.Vba.SavedModules.Doubt(projectId, moduleName);

    private static void RemoveComponent(DispatchObject project, string moduleName)
    {
        using var components = project.GetObject("VBComponents")
            ?? throw new InvalidOperationException("the project would not list its components");
        using var component = FindComponent(components, moduleName)
            ?? throw new InvalidOperationException($"no module named {moduleName} is in the project");

        components.InvokeWithObject("Remove", component);
    }

    /// <summary>
    /// The header lines of a file, which is everything up to the first line of code.
    /// </summary>
    private static string HeaderOf(string source, string moduleName)
    {
        var header = new List<string>();
        var scanner = new ModuleSync.HeaderPreambleScanner();

        foreach (var line in ModuleSync
            .NormaliseEol(source)
            .Split('\n'))
        {
            if (scanner.IsHeaderLine(line))
            {
                header.Add(line);
                continue;
            }

            if (header.Count > 0 || !string.IsNullOrWhiteSpace(line))
            {
                break;
            }
        }

        // Ensure VB_Name matches moduleName even if the file on disk was renamed so VBE imports
        // under the expected component name rather than leaving an orphaned module.
        var hasVbName = false;

        for (var idx = 0; idx < header.Count; idx++)
        {
            if (
                header[idx]
                    .TrimStart()
                    .StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase)
            )
            {
                header[idx] = $"Attribute VB_Name = \"{moduleName}\"";
                hasVbName = true;
            }
        }

        if (!hasVbName)
        {
            header.Add($"Attribute VB_Name = \"{moduleName}\"");
        }

        return string.Join("\r\n", header);
    }

    /// <summary>
    /// Updates an existing module's code and, for standard and class modules whose raw module-level
    /// or member-level Attribute lines changed (or whose member attributes were disturbed by a line
    /// rewrite), re-imports the attribute-bearing structure while preserving open code panes.
    /// </summary>
    private static string? UpdateComponent(
        DispatchObject project,
        SyncItem item,
        WriteModuleText write,
        string projectId
    )
    {
        var body = ModuleSync.BodyForImport(item.PayloadSource);
        using var components = project.GetObject("VBComponents");
        using var existing = components is null ? null : FindComponent(components, item.ModuleName);
        var componentType = existing?.GetInt32("Type") ?? 0;

        if (existing is null || components is null || componentType is not (1 or 2))
        {
            return write(item.ModuleName, body, projectId);
        }

        var hasHeader = HasHeaderPreamble(item.PayloadSource);
        var hasBodyAttrs = HasBodyAttributeLines(item.PayloadSource);
        var desiredProfile = hasHeader || hasBodyAttrs
            ? NormalizedAttributeProfile(item.PayloadSource, item.ModuleName)
            : null;

        var attributesDiffer = false;

        if (desiredProfile is not null)
        {
            var liveKind = componentType == 2 ? "class" : "standard";
            var beforeBody = Engine.ProjectReader.ReadSource(existing) ?? string.Empty;
            var liveFullBefore = FullSourceFor(existing, projectId, item.ModuleName, liveKind, beforeBody);
            attributesDiffer =
                !string.Equals(
                    NormalizedAttributeProfile(liveFullBefore, item.ModuleName),
                    desiredProfile,
                    StringComparison.Ordinal
                );

            if (attributesDiffer && project.GetInt32("Mode") != 2)
            {
                return $"{item.ModuleName} was not imported while stopped: changing module or member attributes requires design mode.";
            }
        }

        if (write(item.ModuleName, body, projectId) is { } refused)
        {
            return refused;
        }

        if (!attributesDiffer && hasBodyAttrs && desiredProfile is not null)
        {
            var liveKind = componentType == 2 ? "class" : "standard";
            var liveFullAfter = ExportedFullSource(existing, item.ModuleName, liveKind, body, out var exportedOk);
            attributesDiffer = exportedOk
                && !string.Equals(
                    NormalizedAttributeProfile(liveFullAfter, item.ModuleName),
                    desiredProfile,
                    StringComparison.Ordinal
                );
        }

        if (!attributesDiffer)
        {
            return null;
        }

        if (project.GetInt32("Mode") != 2)
        {
            return $"{item.ModuleName} could not update its raw attributes outside design mode.";
        }

        return ReimportComponentWithAttributes(project, components, existing, componentType, item, body);
    }

    private static string? ReimportComponentWithAttributes(
        DispatchObject project,
        DispatchObject components,
        DispatchObject existing,
        int existingType,
        SyncItem item,
        string expectedBody
    )
    {
        var hadOpenPane = false;
        var wasActivePane = false;

        try
        {
            using var vbe = project.GetObject("VBE");

            if (vbe is not null)
            {
                var targetProjectId = Engine.ProjectReader.Identity(project).Id;

                using (var activePane = vbe.GetObject("ActiveCodePane"))
                using (var activeMod = activePane?.GetObject("CodeModule"))
                using (var activeComp = activeMod?.GetObject("Parent"))
                using (var activeColl = activeComp?.GetObject("Collection"))
                using (var activeProj = activeColl?.GetObject("Parent"))
                {
                    if (
                        activeComp is not null
                        && activeProj is not null
                        && string.Equals(
                            activeComp.GetString("Name"),
                            item.ModuleName,
                            StringComparison.OrdinalIgnoreCase
                        )
                        && string.Equals(
                            Engine.ProjectReader.Identity(activeProj).Id,
                            targetProjectId,
                            StringComparison.OrdinalIgnoreCase
                        )
                    )
                    {
                        wasActivePane = true;
                        hadOpenPane = true;
                    }
                }

                using var panes = vbe.GetObject("CodePanes");
                var paneCount = panes?.GetInt32("Count") ?? 0;

                for (var p = 1; p <= paneCount; p++)
                {
                    using var pane = panes!.GetItem(p);
                    using var mod = pane?.GetObject("CodeModule");
                    using var comp = mod?.GetObject("Parent");

                    if (!string.Equals(comp?.GetString("Name"), item.ModuleName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    using var coll = comp!.GetObject("Collection");
                    using var ownerProj = coll?.GetObject("Parent");

                    if (
                        ownerProj is not null
                            && string.Equals(
                                Engine.ProjectReader.Identity(ownerProj).Id,
                                targetProjectId,
                                StringComparison.OrdinalIgnoreCase
                            )
                    )
                    {
                        hadOpenPane = true;
                        using var win = pane!.GetObject("Window");
                        win?.Invoke("Close");
                        break;
                    }
                }
            }
        }

        catch
        {
            // Code-pane inspection is best-effort.
        }

        var ansi = AnsiText.For((int)Interop.Win32.GetACP());
        var staging = Path.Combine(Path.GetTempPath(), $"xlide-attr-{Guid.NewGuid():N}");
        var backupExt = existingType == 2 ? ".cls" : ".bas";
        var targetExt = HasClassHeader(item.PayloadSource)
            || (existingType == 2 && !string.Equals(item.ModuleKind, "standard", StringComparison.OrdinalIgnoreCase))
            || string.Equals(item.ModuleKind, "class", StringComparison.OrdinalIgnoreCase)
            ? ".cls"
            : ".bas";
        var backupPath = Path.Combine(staging, $"backup-{item.ModuleName}{backupExt}");
        var importPath = Path.Combine(staging, $"{item.ModuleName}{targetExt}");

        try
        {
            Directory.CreateDirectory(staging);
            existing.Invoke("Export", backupPath);
            var backupExported = File.Exists(backupPath);
            var importText = BuildAnsiImportableSource(item.PayloadSource, item.ModuleName, ansi, out var sanitizedAny);
            File.WriteAllText(importPath, importText, ansi);

            // Free the module name before Remove so VBE never suffixes the imported replacement
            // if COM defers tearing down the outgoing component wrapper.
            try
            {
                var scratchName = $"__xlide_{Guid.NewGuid():N}"[..24];
                existing.SetString("Name", scratchName);
            }

            catch
            {
                // Proceed with Remove directly if rename is declined.
            }

            components.InvokeWithObject("Remove", existing);

            try
            {
                components.Invoke("Import", importPath);
            }

            catch (Exception importEx)
            {
                RestoreBackupComponent(
                    project,
                    components,
                    backupPath,
                    backupExported,
                    item.ModuleName,
                    expectedBody,
                    hadOpenPane,
                    wasActivePane
                );
                return $"{item.FileName} ({importEx.Message.Trim()})";
            }

            using var reimported = FindComponent(components, item.ModuleName);

            if (reimported is null)
            {
                RestoreBackupComponent(
                    project,
                    components,
                    backupPath,
                    backupExported,
                    item.ModuleName,
                    expectedBody,
                    hadOpenPane,
                    wasActivePane
                );
                return $"the editor imported {item.FileName} but no module named {item.ModuleName} appeared";
            }

            if (sanitizedAny)
            {
                RestoreUnicodeCodeLines(reimported, expectedBody);
            }

            if (hadOpenPane)
            {
                ReopenCodePane(project, reimported, wasActivePane);
            }

            return null;
        }

        finally
        {
            TryDelete(backupPath);
            TryDelete(importPath);
            TryDeleteFolder(staging);
        }
    }

    private static void RestoreBackupComponent(
        DispatchObject project,
        DispatchObject components,
        string backupPath,
        bool backupExported,
        string moduleName,
        string fallbackBody,
        bool hadOpenPane,
        bool wasActivePane
    )
    {
        if (!backupExported || !File.Exists(backupPath))
        {
            return;
        }

        try
        {
            components.Invoke("Import", backupPath);
            using var restored = FindComponent(components, moduleName);

            if (restored is not null)
            {
                RestoreUnicodeCodeLines(restored, fallbackBody);

                if (hadOpenPane)
                {
                    ReopenCodePane(project, restored, wasActivePane);
                }
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"sync: backup component for {moduleName} could not be restored ({ex.Message})");
        }
    }

    private static void ReopenCodePane(DispatchObject project, DispatchObject component, bool makeActive)
    {
        try
        {
            using var codeModule = component.GetObject("CodeModule");
            using var pane = codeModule?.GetObject("CodePane");
            pane?.Invoke("Show");

            if (makeActive && pane is not null)
            {
                using var vbe = project.GetObject("VBE");
                vbe?.SetObject("ActiveCodePane", pane);
            }
        }

        catch
        {
            // Best-effort pane restoration.
        }
    }

    private static bool IsRawAttributeLine(ReadOnlySpan<char> line)
    {
        var trimmed = line.TrimStart();

        if (!trimmed.StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        var rest = trimmed["Attribute ".Length..].TrimStart();
        var eq = rest.IndexOf('=');

        if (eq <= 0)
        {
            return false;
        }

        var lhs = rest[..eq].TrimEnd();
        return lhs.StartsWith("VB_", StringComparison.OrdinalIgnoreCase)
            || lhs.IndexOf(".VB_", StringComparison.OrdinalIgnoreCase) > 0;
    }

    private static bool HasClassHeader(string source)
    {
        foreach (var rawLine in source
            .AsSpan()
            .EnumerateLines())
        {
            var trimmed = rawLine.Trim();

            if (trimmed.IsEmpty)
            {
                continue;
            }

            return trimmed.StartsWith("VERSION ", StringComparison.OrdinalIgnoreCase)
                && trimmed.EndsWith("CLASS", StringComparison.OrdinalIgnoreCase);
        }

        return false;
    }

    private static bool HasHeaderPreamble(string source)
    {
        var scanner = new ModuleSync.HeaderPreambleScanner();

        foreach (var rawLine in source
            .AsSpan()
            .EnumerateLines())
        {
            if (rawLine.Trim().IsEmpty)
            {
                continue;
            }

            return scanner.IsHeaderLine(rawLine.ToString());
        }

        return false;
    }

    private static bool HasBodyAttributeLines(string source)
    {
        var first = source.IndexOf("Attribute ", StringComparison.OrdinalIgnoreCase);

        if (first < 0)
        {
            return false;
        }

        var second = source.IndexOf("Attribute ", first + "Attribute ".Length, StringComparison.OrdinalIgnoreCase);

        if (
            second < 0
            && source
                .AsSpan()
                .TrimStart()
                .StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        var scanner = new ModuleSync.HeaderPreambleScanner();
        var seenHeader = false;
        var inHeader = true;

        foreach (var rawLine in ModuleSync
            .NormaliseEol(source)
            .Split('\n'))
        {
            if (inHeader)
            {
                if (scanner.IsHeaderLine(rawLine))
                {
                    seenHeader = true;
                    continue;
                }

                if (!seenHeader && string.IsNullOrWhiteSpace(rawLine))
                {
                    continue;
                }

                inHeader = false;
            }

            if (IsRawAttributeLine(rawLine))
            {
                return true;
            }
        }

        return false;
    }

    private static string NormalizedAttributeProfile(string source, string moduleName)
    {
        var lines = new List<string>();
        var scanner = new ModuleSync.HeaderPreambleScanner();
        var seenHeader = false;
        var inHeader = true;
        var hasVbName = false;

        foreach (var rawLine in ModuleSync
            .NormaliseEol(source)
            .Split('\n'))
        {
            if (inHeader)
            {
                if (scanner.IsHeaderLine(rawLine))
                {
                    seenHeader = true;
                    var trimmedHeader = rawLine.Trim();

                    if (trimmedHeader.StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase))
                    {
                        lines.Add($"Attribute VB_Name = \"{moduleName}\"");
                        hasVbName = true;
                    }

                    else
                    {
                        lines.Add(trimmedHeader);
                    }

                    continue;
                }

                if (!seenHeader && string.IsNullOrWhiteSpace(rawLine))
                {
                    continue;
                }

                if (!hasVbName)
                {
                    lines.Add($"Attribute VB_Name = \"{moduleName}\"");
                    hasVbName = true;
                }

                inHeader = false;
            }

            if (IsRawAttributeLine(rawLine))
            {
                var trimmedAttr = rawLine.Trim();

                if (trimmedAttr.StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase))
                {
                    lines.Add($"Attribute VB_Name = \"{moduleName}\"");
                }

                else
                {
                    lines.Add(trimmedAttr);
                }
            }
        }

        if (inHeader && !hasVbName)
        {
            lines.Add($"Attribute VB_Name = \"{moduleName}\"");
        }

        return string.Join("\n", lines);
    }

    private static string BuildAnsiImportableSource(
        string source,
        string moduleName,
        Encoding ansi,
        out bool sanitizedAnyCodeLine
    )
    {
        sanitizedAnyCodeLine = false;
        var normalized = ModuleSync.NormaliseEol(source);

        if (normalized.EndsWith('\n'))
        {
            normalized = normalized[..^1];
        }

        var rawLines = normalized.Length == 0 ? [] : normalized.Split('\n');
        var output = new List<string>(rawLines.Length + 2);
        var scanner = new ModuleSync.HeaderPreambleScanner();
        var seenHeader = false;
        var inHeader = true;
        var wroteVbName = false;

        foreach (var line in rawLines)
        {
            if (inHeader)
            {
                if (scanner.IsHeaderLine(line))
                {
                    seenHeader = true;

                    if (
                        line
                            .TrimStart()
                            .StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        output.Add($"Attribute VB_Name = \"{moduleName}\"");
                        wroteVbName = true;
                    }

                    else
                    {
                        output.Add(line);
                    }

                    continue;
                }

                if (!seenHeader && string.IsNullOrWhiteSpace(line))
                {
                    continue;
                }

                if (!wroteVbName)
                {
                    output.Add($"Attribute VB_Name = \"{moduleName}\"");
                    wroteVbName = true;
                }

                inHeader = false;
            }

            if (IsRawAttributeLine(line))
            {
                if (
                    line
                        .TrimStart()
                        .StartsWith("Attribute VB_Name", StringComparison.OrdinalIgnoreCase)
                )
                {
                    output.Add($"Attribute VB_Name = \"{moduleName}\"");
                }

                else
                {
                    output.Add(line);
                }
            }

            else
            {
                output.Add(SanitizeLineForAnsi(line, ansi, out var wasSanitized));
                sanitizedAnyCodeLine |= wasSanitized;
            }
        }

        if (inHeader && !wroteVbName)
        {
            output.Add($"Attribute VB_Name = \"{moduleName}\"");
        }

        return string.Join("\r\n", output) + "\r\n";
    }

    private static string SanitizeLineForAnsi(string line, Encoding ansi, out bool wasSanitized)
    {
        wasSanitized = false;

        if (!ContainsNonAscii(line))
        {
            return line;
        }

        var bytes = ansi.GetBytes(line);

        if (string.Equals(ansi.GetString(bytes), line, StringComparison.Ordinal))
        {
            return line;
        }

        wasSanitized = true;
        var sb = new StringBuilder(line.Length);

        for (var i = 0; i < line.Length; i++)
        {
            if (line[i] <= 0x7F)
            {
                sb.Append(line[i]);
                continue;
            }

            var sliceLen = char.IsHighSurrogate(line[i]) && i + 1 < line.Length && char.IsLowSurrogate(line[i + 1])
                ? 2
                : 1;
            var token = line.Substring(i, sliceLen);
            var tokenBytes = ansi.GetBytes(token);
            sb.Append(string.Equals(ansi.GetString(tokenBytes), token, StringComparison.Ordinal) ? token : "?");

            if (sliceLen == 2)
            {
                i++;
            }
        }

        return sb.ToString();
    }

    private static void RestoreUnicodeCodeLines(DispatchObject component, string expectedBody)
    {
        using var codeModule = component.GetObject("CodeModule");

        if (codeModule is null)
        {
            return;
        }

        var current = Engine.ProjectReader.ReadSource(component) ?? string.Empty;

        if (string.Equals(current, expectedBody, StringComparison.Ordinal))
        {
            return;
        }

        var currentLines = SplitCodeLines(current);
        var expectedLines = SplitCodeLines(expectedBody);

        var currentLead = CountLeadingBlankLines(currentLines);
        var expectedLead = CountLeadingBlankLines(expectedLines);

        if (currentLines.Length - currentLead == expectedLines.Length - expectedLead && currentLead != expectedLead)
        {
            if (currentLead > expectedLead)
            {
                codeModule.Invoke("DeleteLines", 1, currentLead - expectedLead);
            }

            else
            {
                var blanks = string.Join("\r\n", Enumerable.Repeat(string.Empty, expectedLead - currentLead));
                codeModule.Invoke("InsertLines", 1, blanks);
            }

            current = Engine.ProjectReader.ReadSource(component) ?? string.Empty;
            currentLines = SplitCodeLines(current);
        }

        if (currentLines.Length == expectedLines.Length)
        {
            for (var i = 0; i < expectedLines.Length; i++)
            {
                if (
                    !string.Equals(currentLines[i], expectedLines[i], StringComparison.Ordinal)
                    && ContainsNonAscii(expectedLines[i])
                )
                {
                    codeModule.Invoke("ReplaceLine", i + 1, expectedLines[i]);
                }
            }
        }
    }

    private static bool ContainsNonAscii(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] > 0x7F)
            {
                return true;
            }
        }

        return false;
    }

    private static string[] SplitCodeLines(string text)
    {
        if (text.Length == 0)
        {
            return [];
        }

        var normalized = ModuleSync.NormaliseEol(text);

        if (normalized.EndsWith('\n'))
        {
            normalized = normalized[..^1];
        }

        return normalized.Length == 0 ? [string.Empty] : normalized.Split('\n');
    }

    private static int CountLeadingBlankLines(string[] lines)
    {
        var count = 0;

        while (count < lines.Length && lines[count].Length == 0)
        {
            count++;
        }

        return count;
    }

    /// <summary>A form's CODE row - the .frm - as against its design row or any other module.</summary>
    private static bool IsFormCode(SyncItem item) =>
        !item.IsDesign && string.Equals(item.ModuleKind, "userform", StringComparison.OrdinalIgnoreCase);

    private static DispatchObject? FindComponent(DispatchObject components, string name) =>
        components.FirstItemMatching(
            component => string.Equals(component.GetString("Name"), name, StringComparison.OrdinalIgnoreCase)
        );

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"sync: a temporary file was left behind at {path} ({ex.Message})");
        }
    }
}
