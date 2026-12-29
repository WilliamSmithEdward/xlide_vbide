using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Vba;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Engine;

/// <summary>Everything the engine needs to know about one project at one moment.</summary>
/// <param name="ProjectId">Stable identity of the project within this session.</param>
/// <param name="DisplayName">What the developer calls it: the workbook's file name.</param>
/// <param name="Generation">Increases whenever any module's text changes.</param>
/// <param name="Modules">Every module, with its current text.</param>
/// <param name="ConditionalConstants">
/// The project's own `#If` arguments, raw as the VBE property holds them, or null when the saved
/// package names none. In Access they come from the host's option instead (#277). Without them
/// every `#If MY_FLAG` is undecidable and both arms are analyzed (xlide_vscode#63).
/// </param>
/// <param name="ReferenceGuids">
/// The type library GUIDs this project references, as the references declare them. A project
/// that references another application's library can name its types - an Excel workbook that
/// references Word compiles `Dim wd As Word.Application` - and the analyzer checks those members
/// against that application's model. Without the list it knows only the host and reports a
/// compile error on code that compiles (#21's release, 2026-09-21).
/// </param>
/// <param name="ReferenceNames">
/// The name of every reference, broken ones included, as each calls itself, and null unless
/// every one of them was read: the analyzer reports a type qualified by a library not among
/// them, so a list missing one would report code that compiles.
/// </param>
/// <param name="ProjectName">The project's own name, which qualifies its types like a library's.</param>
internal sealed record ProjectSnapshot(
    string ProjectId,
    string DisplayName,
    int Generation,
    EngineModule[] Modules,
    string? ConditionalConstants = null,
    string[]? ReferenceGuids = null,
    ProjectReference[]? References = null,
    string[]? ReferenceNames = null,
    string? ProjectName = null,
    EngineReferenceProject[]? ReferenceProjects = null,
    DesignsFile? Designs = null
);

/// <summary>
/// The database an Access project's forms and reports are read from (#240).
///
/// A form there is an object in the database, not a component of the project: the VBE lists
/// `Form_Orders` as a document module and says nothing about what it is or what controls it
/// holds. The engine reads that from the file, so the file is named to it, and its size and last
/// write ride along as the stamp: saving a form's design changes what its module can name
/// without one character of any module moving, and the stamp is what makes that a reseed.
/// </summary>
/// <param name="Path">The database's full path.</param>
/// <param name="Stamp">Its size and last write time, or "?" when the file would not say.</param>
internal sealed record DesignsFile(string Path, string Stamp)
{
    /// <summary>The project's database, in Access, when it has a file. Null everywhere else.</summary>
    public static DesignsFile? Of(DispatchObject project) =>
        HostApp.Name is "access" ? Of(ProjectReader.SavedPathOf(project)) : null;

    /// <summary>The database at <paramref name="savedPath"/>, in Access, when already known.</summary>
    public static DesignsFile? Of(string? savedPath)
    {
        if (HostApp.Name is not "access" || savedPath is not { Length: > 0 } path)
        {
            return null;
        }

        try
        {
            var file = new FileInfo(path);
            return new DesignsFile(path, file.Exists ? $"{file.Length}@{file.LastWriteTimeUtc.Ticks}" : "?");
        }

        catch (Exception ex) when (
            ex is IOException
                or UnauthorizedAccessException
                or ArgumentException
                or NotSupportedException
        )
        {
            // Named anyway: the engine asks the file itself and treats a refusal as "not known".
            return new DesignsFile(path, "?");
        }
    }
}

/// <summary>
/// One of a project's type library references, as the reference declares itself.
/// </summary>
/// <param name="Name">What the library calls itself: Word, stdole, a component's own name.</param>
/// <param name="LibraryId">
/// Its identity, which is what the analyzer's table is keyed on. The VBE calls the property it
/// is read from GUID, and so does the api; the name here only avoids colliding with the type.
/// </param>
/// <param name="Broken">
/// Whether the VBE cannot resolve it. A broken reference is left out of what the engine is told,
/// because the compiler cannot use it either, but it is reported here: a project whose Word
/// reference is broken and one that never had it look identical from the findings alone.
/// </param>
/// <param name="IsProject">
/// Whether it is another VBA project rather than a type library (`Reference.Type` 1): an .xlam,
/// a Word template. Such a reference has no GUID, and its path is the referenced file (#207).
/// </param>
internal readonly record struct ProjectReference(
    string Name,
    string LibraryId,
    bool Broken,
    string FullPath = "",
    bool IsProject = false
);

/// <summary>
/// Reads module sources out of the editor.
///
/// Every call here crosses into the host, so this runs on the host user interface thread and is
/// called deliberately rather than often. Reading a large project is measured in the tens of
/// milliseconds, which is fine when a project opens and not fine per keystroke: keystroke updates
/// send one module's text, not a snapshot.
/// </summary>
internal static class ProjectReader
{
    /// <summary>
    /// Component type as the analyzer names it. The editor reports a numeric kind, and the
    /// distinction matters: a document module has an implicit instance and different rules apply to
    /// it than to a class the user news up.
    /// </summary>
    public static string TypeName(int componentType) => componentType switch
    {
        1 => "standard",
        2 => "class",
        3 => "userform",
        11 or 100 => "document",
        _ => "standard"
    };

    /// <summary>Reads every module of every project the editor has open.</summary>
    public static List<ProjectSnapshot> ReadAll(DispatchObject editor, int generation)
    {
        using var activityScope = HostActivity.Enter("readProjects");
        var snapshots = new List<ProjectSnapshot>();

        using var projects = editor.GetObject("VBProjects");

        if (projects is null)
        {
            return snapshots;
        }

        var projectCount = projects.GetInt32("Count");
        var liveIdentities = new HashSet<nint>();
        var liveProjectIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var liveSavedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        for (var i = 1; i <= projectCount; i++)
        {
            using var project = projects.GetItem(i);

            if (project is null)
            {
                continue;
            }

            var comId = ComIdentityOf(project);

            if (comId != 0)
            {
                liveIdentities.Add(comId);
            }

            string? projectName;

            try
            {
                projectName = project.GetString("Name");
            }

            catch (Exception ex)
            {
                Log.Error("project: could not be read", ex);
                continue;
            }

            var fileName = FileNameOf(project, projectName, comId);
            var savedPath = fileName;

            if (savedPath is { Length: > 0 })
            {
                liveSavedPaths.Add(savedPath);
            }

            var identity = IdentityFrom(projectName, fileName, comId);
            liveProjectIds.Add(identity.Id);

            var snapshot = ReadCore(project, generation, projectName, savedPath, identity);

            if (snapshot is not null)
            {
                snapshots.Add(snapshot);
            }
        }

        PruneClosedProjectCaches(liveIdentities, liveProjectIds, liveSavedPaths);
        return snapshots;
    }

    private static void PruneClosedProjectCaches(
        HashSet<nint> liveIdentities,
        HashSet<string> liveProjectIds,
        HashSet<string> liveSavedPaths
    )
    {
        if (RealNames.Count > 0)
        {
            foreach (var key in RealNames.Keys
                .Where(id => !liveIdentities.Contains(id))
                .ToArray())
            {
                RealNames.Remove(key);
            }
        }

        if (ClassesLastPass.Count > 0)
        {
            foreach (var key in ClassesLastPass.Keys
                .Where(path => !liveSavedPaths.Contains(path))
                .ToArray())
            {
                ClassesLastPass.Remove(key);
            }
        }

        if (DocumentTypes.Count > 0)
        {
            foreach (var key in DocumentTypes.Keys.ToArray())
            {
                var sep = key.IndexOf('\0');
                var projectId = sep >= 0 ? key[..sep] : key;

                if (!liveProjectIds.Contains(projectId))
                {
                    DocumentTypes.Remove(key);
                }
            }
        }
    }

    /// <summary>
    /// The identity a project is addressed by, and the name the developer knows it by.
    ///
    /// The project's own Name is "VBAProject" for nearly every workbook, so addressing by Name
    /// made two open workbooks the same project everywhere downstream: the engine merged their
    /// modules, findings crossed workbooks, and a write aimed at whichever came first. A saved
    /// workbook's full file path is unique among the open ones and stable for the session, so
    /// that is the identity.
    ///
    /// TWO UNSAVED WORKBOOKS HAVE NEITHER. Both answer "VBAProject" to Name and both raise when
    /// asked for a FileName, so both used to land on the same id, and everything keyed by it
    /// collided: `liveKey(projectId, moduleName)` made one workbook's Sheet1 the other's, the
    /// engine seeded one over the other, and the skip compared the wrong workbook's sources.
    /// Reported from a live session with two new workbooks open (2026-08-08).
    ///
    /// So an unsaved project is identified by its own COM identity, which is what COM means by
    /// identity: the canonical IUnknown for the object. It is unique among the projects alive at
    /// any moment and stable for as long as the project is, which is exactly the lifetime the id
    /// has to cover. It changes if the workbook is closed and reopened, and that is correct:
    /// that is a different project.
    /// </summary>
    public static (string Id, string DisplayName) Identity(DispatchObject project)
    {
        var name = project.GetString("Name") ?? "VBAProject";
        var comId = ComIdentityOf(project);
        var fileName = FileNameOf(project, name, comId);
        return IdentityFrom(name, fileName, comId);
    }

    private static (string Id, string DisplayName) IdentityFrom(string? projectName, string? fileName, nint comIdentity)
    {
        var name = string.IsNullOrEmpty(projectName) ? "VBAProject" : projectName;

        if (fileName is { Length: > 0 })
        {
            return (fileName.ToLowerInvariant(), Path.GetFileName(fileName));
        }

        // Unsaved. The name alone is not an identity, so it is qualified by the object's own.
        return comIdentity == 0 ? (name, name) : ($"{name.ToLowerInvariant()}#{comIdentity:x}", name);
    }

    /// <summary>
    /// The last real file name each project answered, by the project's COM identity, so that
    /// Word's temp name after a save can be answered with the name it stands for. Host thread
    /// only, like everything else here. A project whose file is renamed for real - a Save As -
    /// answers the new name itself and overwrites its entry.
    /// </summary>
    private static readonly Dictionary<nint, string> RealNames = [];

    /// <summary>
    /// The document a project was saved as, or null when it never was.
    ///
    /// ONE READER FOR EVERY CALLER, because Word answers this wrong after a save. Word saves a
    /// document by writing the new bytes beside it, renaming the original to `~WRLnnnn.tmp`,
    /// renaming the new file into place and deleting the temp - and the project's FileName
    /// follows the RENAME of the original, so after every save it names a temp file that no
    /// longer exists, and a different one after the next save (~WRL0001.tmp, then ~WRL0003.tmp,
    /// measured 2026-09-10, lessons.md finding 81). Read raw, that renamed the tree's project
    /// after every save, restarted the analysis under a new path, forgot the source control
    /// folder, and made the document unaddressable by its own name.
    ///
    /// So the last real name a project answered is remembered against its COM identity, and a
    /// temp name answers with it. A project saved before it was ever read - a save between the
    /// editor opening and the first walk - has no memory to fall back on and is resolved through
    /// the host's Documents: Word writes the temp beside the document, so the one document in
    /// that folder is the one. Two documents in one folder and no memory is the case that stays
    /// wrong, and it stays wrong the way it always was.
    /// </summary>
    public static string? FileNameOf(DispatchObject project) =>
        FileNameOf(project, projectName: null, comIdentity: null);

    private static string? FileNameOf(DispatchObject project, string? projectName, nint? comIdentity)
    {
        string? fileName;

        try
        {
            fileName = project.GetString("FileName");
        }

        catch (Exception)
        {
            // Unsaved: the property raises rather than answering empty.
            return null;
        }

        if (fileName is not { Length: > 0 })
        {
            return null;
        }

        if (HostApp.Name != "word")
        {
            return fileName;
        }

        // Word synthesizes `<CurrentWorkingDirectory>\Normal` (with no file extension and no file
        // on disk) for the implicit Normal template before it is saved. Returning that path lets
        // Normal's identity drift whenever Word changes working directory (e.g. System32 to
        // Documents), breaking project lookups and casing. Short-circuit without File.Exists when
        // the extensionless file name matches the project's own Name so we never stall Word's STA
        // thread on a slow UNC working directory.
        var effectiveName = projectName ?? project.GetString("Name");

        if (
            string.IsNullOrEmpty(Path.GetExtension(fileName))
            && (string.Equals(Path.GetFileName(fileName), effectiveName, StringComparison.OrdinalIgnoreCase)
                || !File.Exists(fileName))
        )
        {
            return null;
        }

        var identity = comIdentity ?? ComIdentityOf(project);

        if (!WordSaveTemp.Matches(fileName))
        {
            if (identity != 0)
            {
                RealNames[identity] = fileName;
            }

            return fileName;
        }

        if (identity != 0 && RealNames.TryGetValue(identity, out var remembered))
        {
            return remembered;
        }

        var beside = WordDocumentBeside(fileName);

        if (beside is null)
        {
            Log.Warn(
                $"project: Word names its project's file {Path.GetFileName(fileName)}, its save-time temp, "
                    + "and no document of the host's sits alone beside it; the temp name stands"
            );
            return fileName;
        }

        Log.Info(
            $"project: Word names its project's file {Path.GetFileName(fileName)}, its save-time temp; "
                + $"resolved to {Path.GetFileName(beside)}, the one document beside it"
        );

        if (identity != 0)
        {
            RealNames[identity] = beside;
        }

        return beside;
    }

    /// <summary>
    /// The one open document in the folder Word's temp sits in, through the host's own Documents
    /// collection - or null when there is none, or more than one, or the host cannot be reached.
    /// </summary>
    private static string? WordDocumentBeside(string tempPath)
    {
        var folder = Path.GetDirectoryName(tempPath);

        if (string.IsNullOrEmpty(folder))
        {
            return null;
        }

        try
        {
            using var host = HostApplication.Find();
            using var documents = host?.GetObject("Documents");
            var count = documents?.GetInt32("Count") ?? 0;

            string? found = null;

            for (var i = 1; i <= count; i++)
            {
                using var document = documents!.GetItem(i);
                var full = document?.GetString("FullName");

                if (
                    full is null
                        || !string.Equals(Path.GetDirectoryName(full), folder, StringComparison.OrdinalIgnoreCase)
                )
                {
                    continue;
                }

                if (found is not null)
                {
                    // Two beside it is a guess, and a guess here renames somebody's project.
                    return null;
                }

                found = full;
            }

            return found;
        }

        catch (Exception)
        {
            // The host would not answer; the temp name stands until the next read.
            return null;
        }
    }

    /// <summary>
    /// The class modules each project held last pass, so one that APPEARS can be spotted.
    ///
    /// A class that has just arrived may not be the class the saved file describes under that
    /// name, and the saved file is where its default-instance flag is read from. The sync's own
    /// import says so directly (<see cref="Core.Vba.SavedModules.Doubt"/>), but the editor's own
    /// File / Import File goes nowhere near this product - so the appearance is noticed here
    /// instead, where every component is already walked on every pass, and every route in is
    /// covered by one rule rather than by remembering to call one thing from each of them.
    /// </summary>
    private static readonly Dictionary<string, HashSet<string>> ClassesLastPass = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Notes the class modules this pass found, and doubts the ones that were not here before.
    ///
    /// The FIRST pass for a project doubts nothing: everything is new to it, and doubting the
    /// whole project would mean the flag never answered at all. What it is watching for is a name
    /// arriving into a project already being watched.
    /// </summary>
    private static void DoubtClassesThatJustArrived(string? savedPath, HashSet<string> classes)
    {
        if (savedPath is null)
        {
            // Never saved, so there is no saved answer to be wrong, and nothing to doubt.
            return;
        }

        if (ClassesLastPass.TryGetValue(savedPath, out var before))
        {
            foreach (var name in classes)
            {
                if (!before.Contains(name))
                {
                    Log.Info(
                        $"seed: class {name} was not here last pass, so the saved file's "
                            + "header is not trusted for it until the document is saved again"
                    );
                    Core.Vba.SavedModules.Doubt(savedPath, name);
                }
            }
        }

        ClassesLastPass[savedPath] = classes;
    }

    /// <summary>
    /// Puts each class module's default-instance flag onto the modules the walk built.
    ///
    /// FOR CLASS MODULES AND NOTHING ELSE. The analyzer consults the flag only for `class`,
    /// because a document module and a form have a default instance by their kind and a standard
    /// module cannot have one at all - so answering for the others would only invite reading it
    /// as a claim about them.
    ///
    /// The answer comes from the SAVED document, because the editor has no property for it and
    /// would only give it up through an export (xlide_vscode#50). So a class created since the
    /// last save answers null, and null is the state that keeps the analyzer quiet - which is the
    /// right way round: the loud state is a false `Variable not defined` on correct code.
    /// </summary>
    private static void FillInPredeclaredIds(string? savedPath, List<EngineModule> modules, HashSet<string> classNames)
    {
        // Recorded even when the set is empty, so that removing a project's last class and
        // importing it back is still seen as an arrival rather than as nothing having happened.
        DoubtClassesThatJustArrived(savedPath, classNames);

        if (classNames.Count == 0)
        {
            // No class module, so nothing asks the question, and a project without one does not
            // pay to have it answered.
            return;
        }

        var saved = SavedModules.For(savedPath);

        for (var at = 0; at < modules.Count; at++)
        {
            var module = modules[at];

            if (module.Type != "class")
            {
                continue;
            }

            var predeclaredId = saved?.PredeclaredIdOf(module.ModuleName);
            var predeclaredText = predeclaredId switch
            {
                true => "predeclared (its bare name is a value)",
                false => "not predeclared (its bare name is a type)",
                null => "unanswered - the saved file cannot vouch for it"
            };
            Log.Verbose($"seed: class {module.ModuleName} is {predeclaredText}");

            // And whether a project that references this one can name it (#207), from the same
            // header and with the same three answers.
            var userMemIds = ReadClassUserMemIds(saved, module.ModuleName, module.Source);
            modules[at] = module with
            {
                PredeclaredId = predeclaredId,
                Exposed = saved?.ExposedOf(module.ModuleName),
                UserMemIds = userMemIds
            };
        }
    }

    private static EngineUserMemId[]? ReadClassUserMemIds(SavedModules? saved, string moduleName, string source)
    {
        var collected = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var savedAttrs = saved?.AttributesOf(moduleName);

        if (savedAttrs is not null)
        {
            foreach (var (member, attrs) in savedAttrs.Members)
            {
                if (attrs.UserMemId is { } id && !string.IsNullOrWhiteSpace(member))
                {
                    collected[member] = id;
                }
            }
        }

        // Also merge live Rubberduck-style '@DefaultMember and '@Enumerator annotations for any
        // targets not already persisted in the saved workbook, so newly imported or edited
        // classes (such as VBA-FastDictionary) work before saving to disk (#497).
        foreach (var annotation in AttributeAnnotations.Read(source).Annotations)
        {
            if (string.IsNullOrWhiteSpace(annotation.Target) || collected.ContainsKey(annotation.Target))
            {
                continue;
            }

            if (annotation.Kind == AnnotationKind.DefaultMember)
            {
                collected[annotation.Target] = 0;
            }

            else if (annotation.Kind == AnnotationKind.Enumerator)
            {
                collected[annotation.Target] = -4;
            }
        }

        if (collected.Count == 0)
        {
            return null;
        }

        return
        [
            .. collected
                .OrderBy(pair => pair.Key, StringComparer.OrdinalIgnoreCase)
                .Select(pair => new EngineUserMemId(pair.Key, pair.Value))
        ];
    }

    /// <summary>
    /// An Access project's own `#If` arguments, raw, or null when they cannot be read or the
    /// project is not the open database's (#277).
    ///
    /// Access keeps its VBA project inside the database, not in a `vbaProject.bin` the saved
    /// package reader can walk, so before this every Access project went to the engine with no
    /// arguments and `#If MY_FLAG` read as False whatever the Project Properties box said. The
    /// host's `Conditional Compilation Arguments` option is that box: measured 2026-12-06 on a
    /// live Access, it read back what was set, and a function's `#If` arm followed it at run time.
    ///
    /// ONLY FOR THE CURRENT DATABASE. The option belongs to the database Access has open; a
    /// library database it references is a second project in the editor, and handing it the
    /// current database's arguments would be a guess.
    /// </summary>
    private static string? AccessConditionalConstants(string? savedPath)
    {
        if (savedPath is not { Length: > 0 })
        {
            return null;
        }

        try
        {
            using var host = HostApplication.Find();
            using var current = host?.GetObject("CurrentProject");
            var currentPath = current?.GetString("FullName");

            if (host is null || !string.Equals(currentPath, savedPath, StringComparison.OrdinalIgnoreCase))
            {
                Log.Verbose(
                    $"seed: no conditional arguments for {savedPath}: the open database is {currentPath ?? "unknown"}"
                );
                return null;
            }

            var raw = host.CallString("GetOption", "Conditional Compilation Arguments");
            Log.Verbose($"seed: conditional arguments for {savedPath}: [{raw ?? "not text"}]");
            return raw;
        }

        catch (Exception ex)
        {
            Log.Error("seed: the conditional compilation arguments could not be read", ex);
            return null;
        }
    }

    /// <summary>
    /// Where the project's document sits on disk, or null when it has never been saved.
    ///
    /// Not <see cref="Identity"/>'s id, which is lowercased for comparison and falls back to a
    /// name plus a COM pointer when there is no file. This wants the real path or nothing.
    /// </summary>
    public static string? SavedPathOf(DispatchObject project) => FileNameOf(project);

    /// <summary>
    /// The canonical IUnknown pointer for an object, which is COM's own definition of identity:
    /// two references to the same object always answer the same value, and two different objects
    /// never do. Zero when it cannot be asked, in which case the caller falls back to the name.
    ///
    /// Queried rather than read off the dispatch pointer we hold, because a QueryInterface for a
    /// different interface may hand back a different pointer for the same object. Only IUnknown
    /// is promised to be canonical.
    /// </summary>
    private static nint ComIdentityOf(DispatchObject project)
    {
        var pointer = project.Pointer;

        if (pointer == 0)
        {
            return 0;
        }

        var iid = new Guid("00000000-0000-0000-C000-000000000046");

        if (System.Runtime.InteropServices.Marshal.QueryInterface(pointer, in iid, out var unknown) < 0)
        {
            return 0;
        }

        // Released at once: the pointer VALUE is the identity, and holding a reference to read a
        // number would be a reference nothing gives back.
        System.Runtime.InteropServices.Marshal.Release(unknown);
        return unknown;
    }

    /// <summary>Reads one project.</summary>
    public static ProjectSnapshot? Read(DispatchObject project, int generation)
    {
        try
        {
            var projectName = project.GetString("Name");

            if (string.IsNullOrEmpty(projectName))
            {
                return null;
            }

            var comId = ComIdentityOf(project);
            var fileName = FileNameOf(project, projectName, comId);
            var savedPath = fileName;
            var identity = IdentityFrom(projectName, fileName, comId);
            return ReadCore(project, generation, projectName, savedPath, identity);
        }

        catch (Exception ex)
        {
            Log.Error("project: could not be read", ex);
            return null;
        }
    }

    private static ProjectSnapshot? ReadCore(
        DispatchObject project,
        int generation,
        string? name,
        string? savedPath,
        (string Id, string DisplayName) identity
    )
    {
        try
        {
            if (string.IsNullOrEmpty(name))
            {
                return null;
            }

            // Asked first, so a locked project is passed over rather than read into a refusal
            // that was logged as an error on every pass it stayed open for.
            if (IsLocked(project))
            {
                Log.Verbose($"project: {name} is locked, so there is nothing of it to analyse");
                return null;
            }

            using var components = project.GetObject("VBComponents");

            if (components is null)
            {
                return null;
            }

            var count = components.GetInt32("Count");
            var modules = new List<EngineModule>(count);

            // A DESIGNER IS A DESIGN-TIME OBJECT, and the editor says so by refusing: asked for
            // one while the project is stopped in the debugger, it answers E_NOINTERFACE and
            // raises its own modal to say it - "System Error &H80004002. No such interface
            // supported". This reader runs on every analysis pass, so a project left in break
            // mode met one modal per pass, twice a second, and the developer could not open the
            // editor without dismissing them (the owner's screenshot, 2026-09-02, against a
            // workbook stopped at a breakpoint).
            //
            // So the mode is asked ONCE per project and the designer walk is skipped outside
            // design mode. The forms simply vouch for no controls while the run is standing -
            // null, the unreadable seed, which is already what an unanswerable designer means -
            // and every module in the project analyses as it always did. Pressing Reset brings
            // the controls back on the next pass.
            var designMode = InDesignMode(project);

            // Which components are classes, gathered as the walk goes. The default-instance flag
            // cannot be filled in DURING the walk: whether the saved file may be trusted for a
            // class depends on whether that class was here last pass, and that is only knowable
            // once every component has been seen. So the walk collects, and the flags go on after.
            var classNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (var i = 1; i <= count; i++)
            {
                using var component = components.GetItem(i);

                if (component is null)
                {
                    continue;
                }

                var moduleName = component.GetString("Name");

                if (string.IsNullOrEmpty(moduleName) || Editor.TestRunService.IsEphemeralGeneratedModule(moduleName))
                {
                    continue;
                }

                var source = ReadSource(component);

                if (source is null)
                {
                    continue;
                }

                var componentType = component.GetInt32("Type");

                // A form's controls ride the seed as implicit members: declared by the designer
                // where the analyzer cannot see, supplied by the one side that can. This is the
                // read the analyzer's #17 fix exists to receive, and it costs a designer walk
                // only for form components, on the host thread this reader already owns.
                var members = componentType == 3 && designMode
                    ? Editor.FormDesignService.ControlMembers(component, identity.Id)
                    : null;

                if (componentType == 3 && Diagnostics.Log.VerboseEnabled)
                {
                    // Null and empty are DIFFERENT seeds - unreadable vs vouched-for-empty
                    // (xlide_vscode#26) - and nothing else says which one a pass sent, which
                    // is exactly what the 2026-08-19 ghost-control hunt needed to see.
                    var detail = members is null
                        ? (designMode ? "no designer answer" : "no designer answer (the project is not in design mode)")
                        : (members.Length == 0
                            ? "0 control(s)"
                            : $"{members.Length} control(s): {string.Join(", ", members.Select(m => m.Name))}");
                    Diagnostics.Log.Verbose($"seed: {moduleName} carries {detail}");
                }

                if (componentType == 2)
                {
                    classNames.Add(moduleName);
                }

                var documentType = componentType == DocumentComponent
                    ? DocumentTypeOf(identity.Id, moduleName, component)
                    : null;

                modules.Add(
                    new EngineModule(moduleName, source, TypeName(componentType), members, DocumentType: documentType)
                );
            }

            FillInPredeclaredIds(savedPath, modules, classNames);

            // Read from the same saved package the attribute headers come from, which is already
            // open and cached by the time this runs. An Access database is not such a package,
            // so there the host is asked instead.
            var constants = HostApp.Name is "access"
                ? AccessConditionalConstants(savedPath)
                : SavedModules.For(savedPath)?.ConditionalConstants;

            var references = ReferencesOf(project, out var referencesComplete);
            return new ProjectSnapshot(
                identity.Id,
                identity.DisplayName,
                generation,
                [.. modules],
                constants,
                ReferenceGuidsOf(references),
                references,
                ReferenceNamesOf(references, referencesComplete),
                name,
                ReferenceProjectsOf(references, referencesComplete),
                DesignsFile.Of(savedPath)
            );
        }

        catch (Exception ex)
        {
            Log.Error("project: could not be read", ex);
            return null;
        }
    }

    /// <summary>
    /// Every type library the project references, broken ones included.
    ///
    /// Read from the live project, which is where this product's truth lives; the extension
    /// reads the same facts out of the saved file's dir stream. The GUID is the identity a
    /// reference declares, and the analyzer's own table maps it to the application whose model
    /// answers - so nothing here knows which GUID is Word, and nothing here goes stale when
    /// another library is modelled upstream.
    ///
    /// A reference that cannot be read at all is skipped rather than failing the read: a project
    /// with one unreadable reference still analyses, and losing its OTHER references would turn
    /// valid code red, which is the very failure this exists to prevent.
    ///
    /// The api's `project` route answers from here too, so what a caller is shown is what the
    /// seed was built from rather than a second walk that can disagree with it.
    /// </summary>
    internal static ProjectReference[] ReferencesOf(DispatchObject project) => ReferencesOf(project, out _);

    /// <summary>
    /// The same walk, saying whether it read every reference. A project always references at
    /// least VBA, so a walk that found none, failed to enumerate, or skipped one it could not
    /// read is INCOMPLETE - and an incomplete list must not be offered as the whole set, which
    /// is what the reference names are judged as.
    /// </summary>
    internal static ProjectReference[] ReferencesOf(DispatchObject project, out bool complete)
    {
        complete = false;

        try
        {
            using var references = project.GetObject("References");
            var count = references?.GetInt32("Count") ?? 0;

            if (count == 0)
            {
                return [];
            }

            var unread = 0;

            var found = new List<ProjectReference>(count);

            for (var index = 1; index <= count; index++)
            {
                try
                {
                    using var reference = references!.GetItem(index);

                    if (reference is null)
                    {
                        unread++;
                        continue;
                    }

                    // A BROKEN REFERENCE HAS NO READABLE GUID, so it is asked about first and
                    // its name is all that comes back. Reading GUID off one raises, which is
                    // what the per-entry catch below would otherwise swallow into nothing.
                    var broken = reference.GetBool("IsBroken");
                    var path = string.Empty;

                    if (!broken)
                    {
                        try
                        {
                            path = reference.GetString("FullPath") ?? string.Empty;
                        }

                        catch (Exception)
                        { /* A readable GUID remains useful without a path. */ }
                    }

                    // vbext_rk_Project. Asked of a broken one too: it says so without a GUID.
                    var isProject = false;

                    try
                    {
                        isProject = reference.GetInt32("Type") == 1;
                    }

                    catch (Exception)
                    { /* Unasked is a type library, which is what it was before. */ }

                    found.Add(
                        new ProjectReference(
                            reference.GetString("Name") ?? string.Empty,
                            broken ? string.Empty : reference.GetString("GUID") ?? string.Empty,
                            broken,
                            path,
                            isProject
                        )
                    );
                }

                catch (Exception ex)
                {
                    unread++;
                    Log.Verbose($"project: a reference could not be read ({ex.GetType().Name})");
                }
            }

            complete = unread == 0 && found.All(one => one.Name.Length > 0);
            return [.. found];
        }

        catch (Exception ex)
        {
            Log.Info($"project: the references could not be enumerated ({ex.GetType().Name})");
            return [];
        }
    }

    /// <summary>
    /// The GUIDs to tell the engine about: the resolvable references, which are the ones the
    /// compiler itself can use. Null when there are none, so the seed carries no empty field.
    /// </summary>
    private static string[]? ReferenceGuidsOf(ProjectReference[] references)
    {
        var guids = references
            .Where(one => !one.Broken && one.LibraryId.Length > 0)
            .Select(one => one.LibraryId)
            .ToArray();

        if (guids.Length > 0)
        {
            Log.Verbose($"project: {guids.Length} reference(s): {string.Join(", ", guids)}");
        }

        return guids.Length == 0 ? null : guids;
    }

    /// <summary>
    /// The name of every reference, broken ones included, for the analyzer's check of a type
    /// qualified by a library the project does not reference. Broken ones count because the
    /// VBE refuses their types for another reason ("Can't find project or library"), not as
    /// undefined. Null unless the walk read every reference: absent keeps that check silent, an
    /// incomplete list would make it report code that compiles.
    /// </summary>
    private static string[]? ReferenceNamesOf(ProjectReference[] references, bool complete) =>
        complete ? [.. references.Select(one => one.Name)] : null;

    /// <summary>
    /// The references that are other VBA projects (#207), each with the id of the project it
    /// points at: the referenced file's path, lowercased as <see cref="Identity"/> lowercases a
    /// saved project's. Null when there are none or the walk was incomplete, like the names
    /// these are sent with. A broken one is left out, because the compiler cannot use it.
    /// </summary>
    private static EngineReferenceProject[]? ReferenceProjectsOf(ProjectReference[] references, bool complete)
    {
        if (!complete)
        {
            return null;
        }

        var projects = references
            .Where(one => one.IsProject && !one.Broken)
            .Select(
                one => new EngineReferenceProject(
                    one.Name,
                    one.FullPath.Length == 0 ? null : one.FullPath.ToLowerInvariant()
                )
            )
            .ToArray();

        if (projects.Length > 0 && Log.VerboseEnabled)
        {
            Log.Verbose(
                $"project: references {string.Join(", ", projects.Select(one => $"project {one.Name} ({one.ProjectId ?? "no path"})"))}"
            );
        }

        return projects.Length == 0 ? null : projects;
    }

    /// <summary>Component types, as the editor numbers them: a workbook, sheet or document's own module.</summary>
    private const int DocumentComponent = 100;

    /// <summary>
    /// What each document module was classified as, by project and module name, for the session.
    /// A sheet does not change kind, a renamed module is a new name, and the classification walks
    /// over a hundred property names, so it is done once rather than on every analysis pass.
    /// </summary>
    private static readonly Dictionary<string, string?> DocumentTypes = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// What a document module's object is, as the analyzer names it: `worksheet`, `chart` or
    /// `workbook` in Excel, `document` in Word, null where it cannot be told.
    ///
    /// Told from the NAMES its Properties collection carries, as the Properties panel tells it
    /// (AddInSession.ClassifyDocument): enumerating names runs no getter, where reading a value
    /// can. Only Excel's document modules come in kinds; Word's one is the document, and the
    /// other hosts' document surfaces are not ones the analyzer models, so they stay unsent.
    /// </summary>
    internal static string? DocumentTypeOf(string projectId, string moduleName, DispatchObject component)
    {
        switch (HostApp.Name)
        {
            case "word":
                return "document";

            case "excel":
                break;

            default:
                return null;
        }

        var key = $"{projectId}\0{moduleName}";

        if (DocumentTypes.TryGetValue(key, out var known))
        {
            return known;
        }

        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        try
        {
            using var properties = component.GetObject("Properties");

            if (properties is null)
            {
                Log.Verbose($"project: {moduleName} Properties returned null; skipping classification cache");
                return null;
            }

            var count = properties.GetInt32("Count");

            if (count <= 0)
            {
                Log.Verbose($"project: {moduleName} Properties returned Count={count}; skipping classification cache");
                return null;
            }

            for (var i = 1; i <= count; i++)
            {
                using var property = properties.GetItem(i);

                try
                {
                    if (property?.GetString("Name") is { Length: > 0 } propertyName)
                    {
                        names.Add(propertyName);
                    }
                }

                catch (Exception)
                {
                    // A property that will not say its name says nothing about the kind.
                }
            }
        }

        catch (Exception ex)
        {
            // Not remembered: a document the editor would not describe this pass may next pass.
            Log.Verbose($"project: {moduleName} could not be classified ({ex.GetType().Name})");
            return null;
        }

        if (names.Count == 0)
        {
            Log.Verbose($"project: {moduleName} yielded no readable property names; skipping classification cache");
            return null;
        }

        var kind = names.Contains("StandardWidth")
            ? "worksheet"
            : names.Contains("Date1904") ? "workbook" : names.Contains(ChartMarker) ? "chart" : null;
        DocumentTypes[key] = kind;
        Log.Verbose(
            $"project: {moduleName} is a {kind ?? "document of no kind this can name"} ({names.Count} properties)"
        );
        return kind;
    }

    /// <summary>A property only a chart sheet's object carries (measured in Excel 16.0).</summary>
    private const string ChartMarker = "HasLegend";

    /// <summary>
    /// Whether a project is locked for viewing: password protected, and not unlocked this
    /// session. Office's own Analysis ToolPak VBA add-in is one. Its name and its file answer;
    /// its components raise "Can't perform operation since the project is protected" (error
    /// 50289, measured 2026-09-22).
    ///
    /// Asked of the project's own Protection rather than learned from the refusal, because the
    /// refusal is an exception on every walk that meets it.
    /// </summary>
    internal static bool IsLocked(DispatchObject project)
    {
        try
        {
            return project.GetInt32("Protection") == LockedProtection;
        }

        catch (Exception)
        {
            // A project that will not say is not assumed locked. What follows reads it or fails
            // on its own terms, which is what it did before this was asked.
            return false;
        }
    }

    /// <summary>`vbext_pp_locked`, the Protection a password-protected project answers.</summary>
    private const int LockedProtection = 1;

    /// <summary>
    /// Whether the project is in design mode, which is the only mode where its forms will hand
    /// over a Designer: 2 is design, 1 is stopped in the debugger, 0 is running.
    ///
    /// A project that will not say what mode it is in counts as NOT design, which is the
    /// conservative way round. Skipping the walk costs a form its implicit members for one pass;
    /// walking a designer that will not answer costs the developer a modal.
    /// </summary>
    private static bool InDesignMode(DispatchObject project)
    {
        try
        {
            return project.GetInt32("Mode") == 2;
        }

        catch (Exception ex)
        {
            Diagnostics.Log.Verbose(
                $"seed: a project would not say its mode ({ex.GetType().Name}); designers left alone"
            );
            return false;
        }
    }

    /// <summary>
    /// Reads a component's whole source. An empty module has no lines at all, and asking such a
    /// module for line one raises rather than returning nothing.
    /// </summary>
    public static string? ReadSource(DispatchObject component)
    {
        try
        {
            using var code = component.GetObject("CodeModule");

            if (code is null)
            {
                return null;
            }

            var lines = code.GetInt32("CountOfLines");
            return lines <= 0 ? string.Empty : code.GetStringIndexed("Lines", 1, lines) ?? string.Empty;
        }

        catch (Exception ex)
        {
            Log.Error("project: a module's source could not be read", ex);
            return null;
        }
    }
}
