using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    /// <summary>
    /// Reads the editor for everything a plan needs. MUST run on the host thread: every line of it
    /// is the object model, which is apartment bound.
    ///
    /// Answers false with a reason when there is nothing to plan against, so the caller can send
    /// that reason rather than an empty plan.
    /// </summary>
    private bool TryGatherSyncInputs(
        IReadOnlyDictionary<string, string> query,
        out SyncInputs? inputs,
        out string? refusal
    )
    {
        inputs = null;
        refusal = null;

        try
        {
            query.TryGetValue("direction", out var direction);
            query.TryGetValue("project", out var project);
            query.TryGetValue("folder", out var asked);
            query.TryGetValue("mode", out var mode);
            query.TryGetValue("folderLayout", out var folderLayoutText);

            var projectId = ProjectIdFromDisplay(project) ?? _shownProject;

            if (string.IsNullOrEmpty(projectId))
            {
                refusal = Refuse("No project is open.");
                return false;
            }

            var remembered = LoadSyncSettings().For(projectId);
            var folder = string.IsNullOrEmpty(asked) ? remembered.Folder : asked;

            if (string.IsNullOrEmpty(folder))
            {
                refusal = Refuse("Choose a folder first. This project has no saved folder.");
                return false;
            }

            // THE PROJECT THAT WAS RESOLVED, not whichever one the editor happens to call active.
            //
            // These two lines used to fall back differently: the identity to the SHOWN project and
            // the modules to ActiveVBProject. Open two workbooks and they are routinely different -
            // measured 2026-08-21, with nothing contrived, a session two seconds after opening
            // DebugFixture and TwinFixture side by side answered a plan titled DebugFixture.xlsm
            // whose rows were TwinFixture's six modules.
            //
            // Applying that plan would export one workbook's modules into the other's folder, or
            // import that folder over the other workbook's code. The lookup takes an identity as
            // well as a display name, so it is given the id that was resolved, and a project that
            // cannot be found is refused rather than swapped for a different one. It is the same
            // defect this helper's own comment records being closed at nine other call sites.
            using var target = FindProjectByDisplayName(projectId);

            if (target is null)
            {
                refusal = Refuse($"{projectId} is no longer open.");
                return false;
            }

            var importing = string.Equals(direction, "import", StringComparison.OrdinalIgnoreCase);

            // Timed because the plan's cost decides what is worth moving off this thread, and a
            // guess about which half is slow is how the wrong half gets optimised.
            var readingAt = System.Diagnostics.Stopwatch.StartNew();
            var targetDisplay = DisplayFromProjectId(projectId);
            var live = ModuleSyncService.ReadLiveModules(
                target,
                _controlDefaults,
                projectId,
                pendingBodyOverlay: modName => _editorSurface?.TryGetPendingDocText(
                    modName,
                    targetDisplay,
                    out var pendSync
                )
                    == true
                    ? pendSync
                    : null
            );
            Log.Verbose($"sync: read {live.Count} module(s) from the editor in {readingAt.ElapsedMilliseconds}ms");

            var folderLayout = ModuleSync.FolderLayoutFrom(
                string.IsNullOrEmpty(folderLayoutText) ? remembered.FolderLayout : folderLayoutText
            );

            inputs = new SyncInputs(
                projectId,
                DisplayFromProjectId(projectId) ?? projectId,
                folder,
                live,
                mode ?? (importing ? remembered.ImportMode : remembered.ExportMode),
                importing,
                folderLayout
            );
            return true;
        }

        catch (Exception ex)
        {
            Log.Error("sync: the project could not be read for a plan", ex);
            refusal = Refuse(ex.Message.Trim());
            return false;
        }
    }

    private static string Refuse(string why) =>
        System.Text.Json.JsonSerializer.Serialize(new SyncErrorReply(why), SyncJsonContext.Default.SyncErrorReply);

    /// <summary>Everything a plan needs that had to be read from the editor.</summary>
    private sealed record SyncInputs(
        string ProjectId,
        string DisplayName,
        string Folder,
        List<LiveModule> Live,
        string? Mode,
        bool Importing,
        FolderLayout FolderLayout = FolderLayout.Folders
    );

    /// <summary>
    /// Works out the plan, and says which planner did.
    ///
    /// NO COM IN HERE, deliberately: everything it touches is the modules already read, the
    /// folder, and the engine. That is what lets the dialog run it off the host thread, and the
    /// reason it matters is measured: on a project of 81,795 lines the shared planner takes
    /// 2,167ms, and every one of those milliseconds used to be Excel frozen (2026-08-09).
    ///
    /// WHICH PLANNER, and only the planner. Both answer the same shape and both are carried out
    /// by the same apply, so the choice changes who DECIDES what an import would do, never who
    /// does it. The companion editor's is the default because the two products write into the
    /// same folders and a developer moves between them: one implementation of file naming,
    /// module classification and staleness cannot disagree with itself. The built-in one is not
    /// a fallback nobody meant to use, because it needs no engine, so import and export keep working
    /// when the engine is down.
    /// </summary>
    private (SyncPlan Plan, string Planner) BuildPlan(SyncInputs inputs)
    {
        var folderAt = System.Diagnostics.Stopwatch.StartNew();
        var onDisk = ModuleSyncService.ReadFolder(
            inputs.Folder,
            recursive: inputs.FolderLayout == FolderLayout.Folders
        );
        Log.Verbose($"sync: read {onDisk.Count} file(s) from the folder in {folderAt.ElapsedMilliseconds}ms");

        var planningAt = System.Diagnostics.Stopwatch.StartNew();
        var wantsShared = !string.Equals(_settings.SyncEngine, "builtIn", StringComparison.OrdinalIgnoreCase);
        var shared = wantsShared
            ? SharedPlan(
                inputs.ProjectId,
                inputs.DisplayName,
                inputs.Folder,
                inputs.Live,
                inputs.Mode,
                inputs.Importing,
                inputs.FolderLayout
            )
            : null;

        var plan = shared
            ?? (inputs.Importing
                ? ModuleSync.PlanImport(
                    inputs.ProjectId,
                    inputs.DisplayName,
                    inputs.Folder,
                    inputs.Live,
                    onDisk,
                    ModuleSync.ImportModeFrom(inputs.Mode),
                    folderLayout: inputs.FolderLayout
                )
                : ModuleSync.PlanExport(
                    inputs.ProjectId,
                    inputs.DisplayName,
                    inputs.Folder,
                    inputs.Live,
                    onDisk,
                    ModuleSync.ExportModeFrom(inputs.Mode),
                    folderLayout: inputs.FolderLayout
                ));

        // A FORM'S DESIGN is this product's own row, and the SHARED planner cannot know about it:
        // the markup belongs to xlide_vbide and the companion editor has never heard of it. So the
        // rows are added to whichever plan came back, from the one implementation Core holds.
        if (shared is not null)
        {
            var designs = inputs.Importing
                ? ModuleSync.DesignRowsForImport(inputs.Live, onDisk)
                : ModuleSync.DesignRowsForExport(
                    inputs.Live,
                    onDisk.ToDictionary(
                        one => ModuleSync.NormalizeRelativePath(one.FileName),
                        StringComparer.OrdinalIgnoreCase
                    ),
                    folderLayout: inputs.FolderLayout
                );

            if (designs.Count > 0)
            {
                plan = new SyncPlan
                {
                    Direction = plan.Direction,
                    ProjectId = plan.ProjectId,
                    ProjectName = plan.ProjectName,
                    Folder = plan.Folder,
                    ExportMode = plan.ExportMode,
                    ImportMode = plan.ImportMode,
                    FolderLayout = plan.FolderLayout,
                    Items = [.. plan.Items, .. designs],
                    Warnings = plan.Warnings
                };
            }
        }

        Log.Verbose(
            $"sync: worked out {plan.Items.Count} row(s) in {planningAt.ElapsedMilliseconds}ms"
                + $" ({(shared is null ? "built in" : "shared")})"
        );

        return (plan, shared is null ? "builtIn" : "xlide");
    }

    /// <summary>
    /// Reads or updates remembered import/export sync settings for one project.
    /// </summary>
    private string HandleSyncSettings(IReadOnlyDictionary<string, string> query)
    {
        query.TryGetValue("action", out _);
        query.TryGetValue("project", out var syncProject);
        query.TryGetValue("folder", out var syncFolder);

        var syncProjectId = ProjectIdFromDisplay(syncProject) ?? _shownProject;

        if (string.IsNullOrEmpty(syncProjectId))
        {
            return System.Text.Json.JsonSerializer.Serialize(
                new SyncErrorReply("No project is open."),
                SyncJsonContext.Default.SyncErrorReply
            );
        }

        try
        {
            var stored = LoadSyncSettings();

            if (
                syncFolder is not null
                    || query.ContainsKey("exportMode")
                    || query.ContainsKey("importMode")
                    || query.ContainsKey("folderLayout")
            )
            {
                // FROM WHAT WAS REMEMBERED, not a fresh record: a fresh one names three
                // fields and drops the fourth, the repository the Source Control pane
                // keeps beside them.
                var was = stored.For(syncProjectId);
                var choice = was with
                {
                    Folder = syncFolder ?? was.Folder,
                    ExportMode = query.TryGetValue("exportMode", out var em) ? em : was.ExportMode,
                    ImportMode = query.TryGetValue("importMode", out var im) ? im : was.ImportMode,
                    FolderLayout = query.TryGetValue("folderLayout", out var fl)
                        ? ModuleSync.NameOf(ModuleSync.FolderLayoutFrom(fl))
                        : was.FolderLayout
                };
                stored = stored.With(syncProjectId, choice);
                SaveSyncSettings(stored);
            }

            var now = stored.For(syncProjectId);
            return System.Text.Json.JsonSerializer.Serialize(
                new SyncSettingsReply(syncProjectId, now.Folder, now.ExportMode, now.ImportMode, now.FolderLayout),
                SyncJsonContext.Default.SyncSettingsReply
            );
        }

        catch (Exception ex)
        {
            Log.Error("sync: settings request failed", ex);
            return System.Text.Json.JsonSerializer.Serialize(
                new SyncErrorReply($"sync failed: {ex.Message.Trim()}"),
                SyncJsonContext.Default.SyncErrorReply
            );
        }
    }

    /// <summary>
    /// Applies a precomputed sync plan on the host thread, so callers can compute the shared plan
    /// off the STA thread and only hop back here for the COM writes and settings update.
    /// </summary>
    private string ApplySyncWithPlan(
        IReadOnlyDictionary<string, string> query,
        string body,
        SyncInputs inputs,
        SyncPlan plan,
        HashSet<string> unwrittenBefore,
        DispatchObject? openedTarget = null
    )
    {
        try
        {
            query.TryGetValue("mode", out var syncMode);
            query.TryGetValue("select", out var syncSelect);
            query.TryGetValue("adjustFolder", out var syncAdjustFolder);
            var adjustFolderAnnotations = string.Equals(syncAdjustFolder, "adjust", StringComparison.OrdinalIgnoreCase)
                || string.Equals(syncAdjustFolder, "true", StringComparison.OrdinalIgnoreCase);

            var ownedTarget = openedTarget is null ? FindProjectByDisplayName(inputs.ProjectId) : null;

            try
            {
                var syncTarget = openedTarget ?? ownedTarget;

                if (syncTarget is null)
                {
                    return System.Text.Json.JsonSerializer.Serialize(
                        new SyncErrorReply($"{inputs.ProjectId} is no longer open."),
                        SyncJsonContext.Default.SyncErrorReply
                    );
                }

                if (plan.Direction == SyncDirection.Import && ProjectModeOf(inputs.ProjectId) != DesignMode)
                {
                    return System.Text.Json.JsonSerializer.Serialize(
                        new SyncErrorReply(
                            "the project is stopped in the debugger; importing now would reset it. Press Reset, then import again"
                        ),
                        SyncJsonContext.Default.SyncErrorReply
                    );
                }

                var remembered = LoadSyncSettings().For(inputs.ProjectId);
                var chosen = !string.IsNullOrWhiteSpace(body)
                    ? new HashSet<string>(
                        body.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries),
                        StringComparer.Ordinal
                    )
                    : syncSelect == "all"
                        ? [.. plan.Items.Select(item => item.Id)]
                        : new HashSet<string>(
                            plan.Items
                                .Where(item => item.Checked)
                                .Select(item => item.Id),
                            StringComparer.Ordinal
                        );

                var applied = ApplySyncHeld(
                    syncTarget,
                    plan,
                    chosen,
                    (component, text, owner) =>
                    {
                        var guardKey = $"{(DisplayFromProjectId(owner) ?? string.Empty).ToLowerInvariant()}"
                            + $"\0{component.ToLowerInvariant()}";

                        if (
                            unwrittenBefore.Contains(guardKey) || _editorSurface?.HasUnwritten(
                                component,
                                DisplayFromProjectId(owner)
                            )
                            == true
                        )
                        {
                            return $"{component} was not imported: it held edits you had not written "
                                + "yet, and importing would have replaced them. They are written to "
                                + "the module now - review them, then import again.";
                        }

                        return WriteModule(component, text, owner, hostRewrite: true, keepEveryCharacter: true);
                    },
                    adjustFolderAnnotations
                );

                SaveSyncSettings(
                    LoadSyncSettings().With(
                        inputs.ProjectId,
                        remembered with
                        {
                            Folder = inputs.Folder,
                            ExportMode = inputs.Importing
                                ? remembered.ExportMode
                                : ModuleSync
                                    .ExportModeFrom(syncMode ?? remembered.ExportMode)
                                    .ToString(),
                            ImportMode = inputs.Importing
                                ? ModuleSync
                                    .ImportModeFrom(syncMode ?? remembered.ImportMode)
                                    .ToString()
                                : remembered.ImportMode,
                            FolderLayout = ModuleSync.NameOf(inputs.FolderLayout)
                        }
                    )
                );

                if (inputs.Importing && (applied.Changed.Count > 0 || applied.Removed.Count > 0))
                {
                    PublishProjects();
                    _analysis?.Reanalyse();
                    ApplyAnnotationsAfterImport(inputs.ProjectId, applied.Changed);
                }

                Log.Info(
                    $"sync: {(inputs.Importing ? "import" : "export")} applied: "
                        + $"{applied.Changed.Count} changed, {applied.Skipped.Count} skipped, "
                        + $"{applied.Removed.Count} removed, {applied.Failed.Count} failed"
                );

                return System.Text.Json.JsonSerializer.Serialize(
                    new SyncApplyReply(
                        $"{applied.Changed.Count} changed, {applied.Skipped.Count} skipped, "
                            + $"{applied.Removed.Count} removed, {applied.Failed.Count} failed",
                        [.. applied.Changed],
                        [.. applied.Skipped],
                        [.. applied.Removed],
                        [.. applied.Failed]
                    ),
                    SyncJsonContext.Default.SyncApplyReply
                );
            }

            finally
            {
                ownedTarget?.Dispose();
            }
        }

        catch (Exception ex)
        {
            Log.Error("sync: the request failed", ex);
            return System.Text.Json.JsonSerializer.Serialize(
                new SyncErrorReply($"sync failed: {ex.Message.Trim()}"),
                SyncJsonContext.Default.SyncErrorReply
            );
        }
    }

    private HashSet<string> CaptureUnwrittenAndFlushForSync()
    {
        var unwrittenBefore = new HashSet<string>(
            (_editorSurface?.DocumentTable ?? [])
                .Where(doc => doc.Unwritten)
                .Select(doc => $"{(doc.Project ?? string.Empty).ToLowerInvariant()}\0{doc.Module.ToLowerInvariant()}"),
            StringComparer.Ordinal
        );
        _editorSurface?.FlushEdits();
        return unwrittenBefore;
    }

    private int _syncApplyInFlight;

    /// <summary>
    /// The import/export dialog, asking. It goes through the same call the xlide api's `sync` route
    /// goes through, so the dialog cannot be shown a plan the api would not answer, and Apply
    /// cannot leave the project in a state the api would not have left it in.
    /// </summary>
    private void OnSyncRequested(int requestId, IReadOnlyDictionary<string, string> arguments, string body)
    {
        // Both plan and apply compute BuildPlan off the STA host thread so the shared planner's
        // engine IPC never blocks Excel's UI thread. Only reading live modules and applying COM
        // writes run on the host thread.
        arguments.TryGetValue("action", out var action);
        var isPlan = action is null or "plan";
        var isApply = action == "apply";
        SyncInputs? inputs = null;
        string? refusal = null;
        HashSet<string>? unwrittenBefore = null;

        var handedOff = false;

        if (isApply)
        {
            if (Interlocked.CompareExchange(ref _syncApplyInFlight, 1, 0) != 0)
            {
                var busyJson = System.Text.Json.JsonSerializer.Serialize(
                    new SyncErrorReply("An import/export apply is already in progress."),
                    SyncJsonContext.Default.SyncErrorReply
                );
                _editorSurface?.ShowSyncResult(requestId, busyJson);
                return;
            }
        }

        try
        {
            if (isApply)
            {
                unwrittenBefore = CaptureUnwrittenAndFlushForSync();
            }

            else if (isPlan)
            {
                _editorSurface?.FlushEdits();
            }

            var offloadPlan = (isPlan || isApply) && TryGatherSyncInputs(arguments, out inputs, out refusal);

            if (offloadPlan)
            {
                var surface = _editorSurface;
                var argsCopy = new Dictionary<string, string>(arguments, StringComparer.OrdinalIgnoreCase);
                handedOff = true;
                _ = Task.Run(() =>
                {
                    try
                    {
                        var (plan, planner) = BuildPlan(inputs!);

                        if (isApply)
                        {
                            var queued = surface?.RunOnHostThread(() =>
                            {
                                try
                                {
                                    var appliedJson = ApplySyncWithPlan(argsCopy, body, inputs!, plan, unwrittenBefore!);
                                    surface.ShowSyncResult(requestId, appliedJson);
                                }

                                finally
                                {
                                    Volatile.Write(ref _syncApplyInFlight, 0);
                                }
                            }) == true;

                            if (!queued)
                            {
                                Volatile.Write(ref _syncApplyInFlight, 0);
                            }

                            return;
                        }

                        var answer = System.Text.Json.JsonSerializer.Serialize(SyncPlanReplyFor(plan, planner), SyncJsonContext.Default.SyncPlanReply);
                        surface?.RunOnHostThread(() => surface.ShowSyncResult(requestId, answer));
                    }

                    catch (Exception ex)
                    {
                        if (isApply)
                        {
                            Volatile.Write(ref _syncApplyInFlight, 0);
                        }

                        Log.Error("sync: the plan could not be worked out", ex);
                        var answer = System.Text.Json.JsonSerializer.Serialize(new SyncErrorReply(ex.Message.Trim()), SyncJsonContext.Default.SyncErrorReply);
                        surface?.RunOnHostThread(() => surface.ShowSyncResult(requestId, answer));
                    }
                });

                return;
            }
        }

        finally
        {
            if (isApply && !handedOff)
            {
                Volatile.Write(ref _syncApplyInFlight, 0);
            }
        }

        if (refusal is null && action == "browse")
        {
            var surface = _editorSurface;

            if (surface is null)
            {
                return;
            }

            // Defer modal FolderPicker.Choose off WebView2's WebMessageReceived callback to avoid
            // nested modal message-loop re-entrancy.
            var capturedArgs = new Dictionary<string, string>(arguments, StringComparer.OrdinalIgnoreCase);
            surface.RunOnHostThread(() =>
            {
                string browseJson;

                try
                {
                    browseJson = ChooseSyncFolder(capturedArgs);
                }

                catch (Exception ex)
                {
                    Log.Error("sync: the dialog's request failed", ex);
                    browseJson = System.Text.Json.JsonSerializer.Serialize(new SyncErrorReply(ex.Message.Trim()), SyncJsonContext.Default.SyncErrorReply);
                }

                _editorSurface?.ShowSyncResult(requestId, browseJson);
            });
            return;
        }

        string json;

        try
        {
            json = refusal ?? HandleSyncSettings(arguments);
        }

        catch (Exception ex)
        {
            Log.Error("sync: the dialog's request failed", ex);
            json = System.Text.Json.JsonSerializer.Serialize(
                new SyncErrorReply(ex.Message.Trim()),
                SyncJsonContext.Default.SyncErrorReply
            );
        }

        _editorSurface?.ShowSyncResult(requestId, json);
    }

    /// <summary>
    /// Raises the system's folder chooser, because a page cannot.
    ///
    /// Modal to the editor's own window, so it cannot end up behind it, and the answer is written
    /// straight into what the project remembers, which is the same state the api's settings route
    /// writes, so choosing a folder either way leaves the product in one place.
    /// </summary>
    private string ChooseSyncFolder(Dictionary<string, string> arguments)
    {
        arguments.TryGetValue("project", out var display);
        arguments.TryGetValue("direction", out var direction);
        var projectId = ProjectIdFromDisplay(display) ?? _shownProject ?? string.Empty;
        var remembered = LoadSyncSettings().For(projectId);

        var chosen = FolderPicker.Choose(
            // The editor's own window, so the chooser is modal to what the developer is looking at
            // rather than to the desktop. Not the page's overlay: that handle is a debug-only
            // affordance for cropping screenshots, and this ships.
            CodePaneTracker.MainWindow(),
            direction == "import"
                ? HostText("ui.vbide.native.dialog.syncImportFolder", "Import modules from this folder")
                : HostText("ui.vbide.native.dialog.syncExportFolder", "Export modules to this folder"),
            arguments.TryGetValue("folder", out var startAt) && startAt.Length > 0 ? startAt : remembered.Folder
        );

        if (chosen is null)
        {
            return System.Text.Json.JsonSerializer.Serialize(
                new SyncSettingsReply(
                    projectId,
                    remembered.Folder,
                    remembered.ExportMode,
                    remembered.ImportMode,
                    remembered.FolderLayout
                ),
                SyncJsonContext.Default.SyncSettingsReply
            );
        }

        var settings = LoadSyncSettings().With(projectId, remembered with { Folder = chosen });
        SaveSyncSettings(settings);
        var now = settings.For(projectId);
        return System.Text.Json.JsonSerializer.Serialize(
            new SyncSettingsReply(projectId, now.Folder, now.ExportMode, now.ImportMode, now.FolderLayout),
            SyncJsonContext.Default.SyncSettingsReply
        );
    }

    /// <summary>
    /// The plan as the COMPANION EDITOR'S planner works it out, running in the engine.
    ///
    /// Answers null when the engine cannot be reached or will not answer, and the caller falls
    /// back to the built-in planner. That fallback is deliberate and it is silent by design in one
    /// direction only: a developer pressing Export while the engine is starting should get their
    /// export, not a dialog about which planner is in charge. It is written to the log every time,
    /// so a session that quietly ran on the other planner can still be told apart afterwards.
    /// </summary>
    private SyncPlan? SharedPlan(
        string projectId,
        string displayName,
        string folder,
        IReadOnlyList<LiveModule> live,
        string? mode,
        bool importing,
        FolderLayout folderLayout
    )
    {
        if (_analysis?.Engine is not { } engine)
        {
            Log.Info("sync: the engine is not up, so the built-in planner is answering this one");
            return null;
        }

        try
        {
            var modules = live
                .Select(module => new Dictionary<string, object>
                {
                    ["name"] = module.Name,
                    ["type"] = module.Kind,
                    ["source"] = module.Source
                })
                .ToList();

            using var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(30));
            var answer = engine
                .SyncPlanAsync(
                    importing ? "import" : "export",
                    displayName,
                    folder,
                    mode,
                    modules,
                    cancellation.Token,
                    ModuleSync.NameOf(folderLayout)
                )
                .GetAwaiter()
                .GetResult();

            if (answer is not { } json)
            {
                Log.Warn("sync: the engine answered nothing; the built-in planner is answering this one");
                return null;
            }

            var read = SharedPlanFrom(json, projectId, displayName, folder, mode, importing, folderLayout);

            if (read is null)
            {
                // The one null path that used to say nothing, which is how a green suite ran on
                // the built-in planner while asking for the shared one.
                Log.Warn(
                    "sync: the engine's plan could not be read"
                        + $" (it answered {json.ValueKind}, {json.GetRawText().Length} chars);"
                        + " the built-in planner is answering"
                );
            }

            return read;
        }

        catch (Exception ex)
        {
            Log.Warn($"sync: the engine could not plan this ({ex.Message}); the built-in planner is answering");
            return null;
        }
    }

    /// <summary>
    /// Reads their plan into ours.
    ///
    /// The two shapes are nearly the same, which is not a coincidence: the built-in planner was
    /// written from theirs. The mapping is spelled out rather than assumed, because the one field
    /// that is easy to get wrong is the payload. LEFT is the source side in BOTH directions:
    /// exporting, the left is the module and the right is the file; importing, the left is the
    /// file and the right is the module, so the raw left is what an apply writes either way.
    /// </summary>
    private static SyncPlan? SharedPlanFrom(
        JsonElement json,
        string projectId,
        string displayName,
        string folder,
        string? mode,
        bool importing,
        FolderLayout folderLayout
    )
    {
        if (!json.TryGetPropertyOfKind("items", JsonValueKind.Array, out var items))
        {
            return null;
        }

        // If folders layout was requested but the engine's planner predates folderLayout support
        // (does not echo folderLayout), fall back to Core's built-in planner which honors '@Folder.
        if (folderLayout == FolderLayout.Folders && !json.TryGetProperty("folderLayout", out _))
        {
            return null;
        }

        var rows = new List<SyncItem>();

        foreach (var item in items.EnumerateArray())
        {
            var status = StatusFrom(item.GetOptionalString("status") ?? string.Empty);
            var payload = item.GetOptionalString("leftRawCode") ?? string.Empty;

            // AN UNCHANGED ROW ARRIVES WITHOUT ITS COMPARISON, AND IS DRAWN FROM ITS OWN TEXT.
            //
            // The engine stops sending line-by-line agreement for a row whose two sides are equal,
            // because that is the whole cost of a plan: 163,000 comparison entries for a project of
            // 81,795 lines, 1,417ms of a 1,710ms plan in the pipe and the JSON either side of it.
            //
            // What is written here is the line that would have survived the condensing anyway, from
            // the same method the built-in planner uses, so an unchanged row is the SAME object
            // whichever planner answered. Anything with a real difference still arrives drawn by
            // their planner, because that picture is of a decision and the decisions are theirs.
            var unchanged = status == SyncStatus.Unchanged;

            rows.Add(new SyncItem
            {
                Id = item.GetOptionalString("id") ?? string.Empty,
                ModuleName = item.GetOptionalString("moduleName") ?? string.Empty,
                ModuleKind = item.GetOptionalString("moduleType") ?? string.Empty,
                FileName = item.GetOptionalString("relativeName") ?? string.Empty,
                Status = status,
                Checked = item.GetBooleanFlag("checked"),
                Detail = item.GetOptionalString("detail") ?? ModuleSync.DetailFor(status),
                Warning = item.GetOptionalString("warning"),
                ExistsInProject = item.GetBooleanFlag("existsInWorkbook"),
                ExistsInFolder = item.GetBooleanFlag("existsInRepo"),
                CannotBeCreated = item.GetBooleanFlag("unsupportedDirectCreation"),
                LeftTitle = item.GetOptionalString("leftTitle") ?? string.Empty,
                RightTitle = item.GetOptionalString("rightTitle") ?? string.Empty,
                Diff = unchanged
                    ? [.. ModuleSync.Identical(ModuleSync.CodeWithoutHeader(payload))]
                    : DiffFrom(item, "diff"),
                DiffWithHeaders = unchanged ? [.. ModuleSync.Identical(payload)] : DiffFrom(item, "diffWithHeaders"),
                PayloadSource = payload,
                DiskFolder = item.GetOptionalString("diskFolder"),
                AnnotatedFolder = item.GetOptionalString("annotatedFolder"),
                FolderAnnotationMismatch = item.GetBooleanFlag("folderAnnotationMismatch")
            });
        }

        var warnings = new List<string>();

        if (json.TryGetPropertyOfKind("warnings", JsonValueKind.Array, out var said))
        {
            foreach (var line in said.EnumerateArray())
            {
                if (line.ValueKind == JsonValueKind.String && line.GetString() is { Length: > 0 } text)
                {
                    warnings.Add(text);
                }
            }
        }

        return new SyncPlan
        {
            Direction = importing ? SyncDirection.Import : SyncDirection.Export,
            ProjectId = projectId,
            ProjectName = displayName,
            Folder = folder,
            ExportMode = ModuleSync.ExportModeFrom(mode),
            ImportMode = ModuleSync.ImportModeFrom(mode),
            FolderLayout = folderLayout,
            Items = rows,
            Warnings = warnings
        };
    }

    private static List<SyncDiffLine> DiffFrom(JsonElement item, string name)
    {
        if (!item.TryGetPropertyOfKind(name, JsonValueKind.Array, out var lines))
        {
            return [];
        }

        var read = new List<SyncDiffLine>();

        foreach (var line in lines.EnumerateArray())
        {
            read.Add(
                new SyncDiffLine(
                    line.GetOptionalInt32("leftNumber"),
                    line.GetOptionalInt32("rightNumber"),
                    line.GetOptionalString("left") ?? string.Empty,
                    line.GetOptionalString("right") ?? string.Empty,
                    (line.GetOptionalString("kind") ?? string.Empty) switch
                    {
                        "changed" => DiffKind.Changed,
                        "added" => DiffKind.Added,
                        "removed" => DiffKind.Removed,
                        _ => DiffKind.Equal
                    }
                )
            );
        }

        return read;
    }

    /// <summary>
    /// Their status word as ours. A word we do not know falls to Unchanged, and SAYS SO.
    ///
    /// Their vocabulary is seven words and this maps all seven, so the fallback is unreachable
    /// today. It is reachable the moment they add an eighth, and the failure would be the quietest
    /// kind there is: a row that means to do something reads as "already the same", is not ticked,
    /// and the developer is told their project and their folder agree. The planner is imported from
    /// a checkout that moves on its own, which is exactly the situation this cannot be silent in.
    /// </summary>
    private static SyncStatus StatusFrom(string status) => status switch
    {
        "will-create" => SyncStatus.WillCreate,
        "will-write" => SyncStatus.WillWrite,
        "will-update" => SyncStatus.WillUpdate,
        "will-remove" => SyncStatus.WillRemove,
        "skipping-import" => SyncStatus.SkippingImport,
        "read-error" => SyncStatus.ReadError,
        "unchanged" => SyncStatus.Unchanged,
        _ => UnknownStatus(status)
    };

    private static SyncStatus UnknownStatus(string status)
    {
        Log.Warn(
            $"sync: the shared planner said '{status}', which this does not know."
                + " The row is being read as unchanged, which may not be what it means."
        );
        return SyncStatus.Unchanged;
    }

    private SyncSettings LoadSyncSettings()
    {
        try
        {
            var settings = SyncSettings.Parse(UserPreferences.Read(UserStateStore.SyncFile));
            _savedSyncJson = settings.ToJson();
            return settings;
        }

        catch (Exception ex)
        {
            Log.Info($"sync: the remembered folders could not be read ({ex.GetType().Name})");
            return SyncSettings.Empty;
        }
    }

    private void SaveSyncSettings(SyncSettings settings)
    {
        try
        {
            var merged = UserPreferences.ApplyChanges(UserStateStore.SyncFile, _savedSyncJson, settings.ToJson());
            _savedSyncJson = SyncSettings
                .Parse(merged)
                .ToJson();
        }

        catch (Exception ex)
        {
            Log.Error("sync: the folder could not be remembered; it holds for this session only", ex);
        }
    }

    /// <summary>
    /// The plan as it goes over the wire. One mapping, so the dialog and the api are looking at the
    /// same rows in the same order with the same words on them.
    /// </summary>
    private static SyncPlanReply SyncPlanReplyFor(SyncPlan plan, string planner) =>
        new(
            plan.Direction == SyncDirection.Import ? "import" : "export",
            plan.ProjectName,
            plan.ProjectId,
            plan.Folder,
            plan.Direction == SyncDirection.Import
                ? plan.ImportMode == ImportMode.TrueUpStandardClass ? "trueUpStandardClass" : "updateOnly"
                : plan.ExportMode == ExportMode.TrueUp ? "trueUp" : "exportAll",
            planner,
            [
                .. plan.Items.Select(
                    item => new SyncItemRow(
                        item.Id,
                        item.ModuleName,
                        item.ModuleKind,
                        item.FileName,
                        ModuleSync.NameOf(item.Status),
                        item.Checked,
                        item.Detail,
                        item.Warning,
                        item.ExistsInProject,
                        item.ExistsInFolder,
                        item.CannotBeCreated,
                        item.LeftTitle,
                        item.RightTitle,
                        // CONDENSED ON THE WAY OUT, not in the plan itself: what a row DOES is decided from
                        // the whole comparison, and only what is SHOWN is shortened. Whole, a project of
                        // 81,795 lines answered 15MB of which every byte was comparison lines, for a dialog
                        // that shows one row at a time (2026-08-09).
                        [
                            .. ModuleSync
                                .Condense(item.Diff)
                                .Select(SyncDiffRowFor)
                        ],
                        [
                            .. ModuleSync
                                .Condense(item.DiffWithHeaders)
                                .Select(SyncDiffRowFor)
                        ],
                        item.DiskFolder,
                        item.AnnotatedFolder,
                        item.FolderAnnotationMismatch
                    )
                )
            ],
            [.. plan.Warnings],
            ModuleSync.NameOf(plan.FolderLayout)
        );

    private static SyncDiffRow SyncDiffRowFor(SyncDiffLine line) =>
        new(line.LeftNumber, line.RightNumber, line.Left, line.Right, ModuleSync.NameOf(line.Kind));
}
