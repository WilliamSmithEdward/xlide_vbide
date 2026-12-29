using System.Diagnostics;
using System.Text;
using Xlide.Vbe.Core.Changes;
using Xlide.Vbe.Core.Scm;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Scm;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * SOURCE CONTROL: git behind the folder a project's modules are exported to.
 *
 * ONE BRAIN, TWO DOORS. The pane's request and the api's `scm` route reach the same three steps:
 * GatherScm reads everything the object model and the change log must supply, ON the host
 * thread, into strings; RunScm runs git and computes the rows OFF it, on a pool thread, and
 * touches no COM at all; ScmApply writes modules, opens tabs and answers, back ON the host
 * thread. An action that changes the project - an import, a checkout - then re-gathers and runs
 * the status again, so what it answers is what the pane will draw next. The api door crosses to
 * the host only for the gather and the apply, because git can take seconds and the host lane's
 * budget is three; the pane's door is already on the host thread when its request arrives, so
 * it gathers inline, and answers through RunOnHostThread like the sync dialog does.
 *
 * Saving exports: a save made through this editor writes the folder in true-up mode, so the
 * folder always equals the last saved workbook. Commit applies the annotations, saves if dirty,
 * exports, and commits the ticked rows' files with `git commit --only`, so files somebody staged
 * outside are left alone. See docs/source-control.md for the design and the wire contract.
 */
internal sealed partial class AddInSession
{
    private static readonly TimeSpan GitDeadline = TimeSpan.FromSeconds(20);

    /// <summary>Fetch, pull and push talk to a network; a credential manager may open a browser.</summary>
    private static readonly TimeSpan GitRemoteDeadline = TimeSpan.FromSeconds(120);
    private const string HistoryFacePrefix = "history:";

    /// <summary>git.exe as last found, or null while it is absent.</summary>
    private GitClient? _gitClient;

    /// <summary>When git was last looked for and not found, so a session without it does not
    /// start a process per status.</summary>
    private long _gitMissedAtTicks = long.MinValue;

    /// <summary>Serializes the initial git.exe probe so concurrent SCM requests do not race
    /// against an in-flight lookup and return spurious noGit errors.</summary>
    private readonly object _gitLocateGate = new();

    /// <summary>
    /// git.exe, found on the first use and LOOKED FOR AGAIN when it was not there: the noGit
    /// state tells the developer to install Git for Windows and press Refresh, and a lookup made
    /// once per session would make that sentence a lie until the next restart. A miss is
    /// remembered for five seconds, because each look starts a process. On the pool thread.
    /// </summary>
    private GitClient? GitNow()
    {
        if (Volatile.Read(ref _gitClient) is { } found)
        {
            return found;
        }

        lock (_gitLocateGate)
        {
            if (Volatile.Read(ref _gitClient) is { } foundLocked)
            {
                return foundLocked;
            }

            var now = Environment.TickCount64;
            var missedAt = Interlocked.Read(ref _gitMissedAtTicks);

            if (missedAt != long.MinValue && now - missedAt < 5000)
            {
                return null;
            }

            var located = GitClient.Locate();

            if (located is not null)
            {
                Volatile.Write(ref _gitClient, located);
            }

            else
            {
                Interlocked.Exchange(ref _gitMissedAtTicks, Environment.TickCount64);
            }

            return located;
        }
    }

    /// <summary>
    /// What this session knows per project under source control: the repository watcher and the
    /// time of the last commit made here, which is the boundary the suggested commit message
    /// reads the change log from. Keyed by project identity, pruned with the workbook.
    /// </summary>
    private readonly Dictionary<string, ScmProjectState> _scm = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>How often the folder or the repository moved on. Only ever compared by the pane.</summary>
    private int _scmStamp;

    /// <summary>
    /// The past-version tabs open on the strip, in opening order: a module's text at one commit,
    /// read-only. Product state like the designer tabs, host-listed so the strip, the `ui` route
    /// and the host agree, and keyed by PROJECT ID for the same reason those are.
    /// </summary>
    private readonly List<HistoryTab> _historyTabs = [];

    /// <summary>The past-version tab holding the active slot, when one is.</summary>
    private HistoryTab? _activeHistoryTab;

    private sealed class ScmProjectState : IDisposable
    {
        public ScmWatch? Watch { get; set; }
        public DateTimeOffset? LastCommitAt { get; set; }

        public void Dispose()
        {
            Watch?.Dispose();
            Watch = null;
        }
    }

    /// <summary>One past-version tab: which module, which project, which commit.</summary>
    private readonly record struct HistoryTab(string Module, string ProjectId, string Short, string Ref, string Text);

    /// <summary>Another open project's part in a repository question: it may share the root.</summary>
    private sealed record ScmOpenProject(string ProjectId, string Display, string Repository, bool Dirty);

    /// <summary>Carried across a re-gather: what the round before did, for the final answer.</summary>
    private sealed record ScmCarry(string Kind, string Detail, string[] Imported, ScmSkippedReply[] Skipped);

    /// <summary>Everything a request needs that had to be read on the host thread.</summary>
    private sealed record ScmGather(
        string Action,
        string ProjectId,
        string Display,
        bool Unsaved,
        string Folder,
        string SuggestedFolder,
        bool Dirty,
        bool InDesignMode,
        List<ScmLiveModule> Live,
        List<(string From, string To)> Renames,
        List<RoundSummary> Rounds,
        List<ScmOpenProject> Others,
        HashSet<string> UnwrittenBefore,
        string? Module,
        string? Ref,
        string? Message,
        string? Name,
        string? Email,
        string? Url,
        string? Remote,
        int Limit,
        List<string> Named,
        string? LiveKind,
        string? LiveCode,
        bool LiveUnwritten,
        ScmCarry? Carry,
        bool CommitPrepared = false
    );

    private enum ScmFollowUp
    {
        None,
        PrepareCommit,
        Committed,
        Undone,
        Export,
        Import,
        Checkout,
        Restore,
        Open
    }

    /// <summary>What the pool thread worked out, and what the host must still do with it.</summary>
    private sealed record ScmWork(
        ScmGather Gather,
        string Json,
        ScmFollowUp FollowUp,
        string? Root,
        List<string> Files,
        List<ScmOpenProject> Projects,
        ScmSkippedReply[] Skipped,
        string? Text,
        string? Kind,
        string? Hash,
        string Detail
    );

    /// <summary>The apply's outcome: the answer, or another round through the same three steps.</summary>
    private sealed record ScmStep(string? Json, ScmGather? Next);

    private static bool IsHistoryFace([System.Diagnostics.CodeAnalysis.NotNullWhen(true)] string? face) =>
        face is not null && face.StartsWith(HistoryFacePrefix, StringComparison.Ordinal);

    private static string HistoryFaceOf(string shortHash) => HistoryFacePrefix + shortHash;

    private static string ShortOf(string hash) => hash.Length > 7 ? hash[..7] : hash;

    private static string ScmError(string error) =>
        System.Text.Json.JsonSerializer.Serialize(new ScmErrorReply(error), ScmJsonContext.Default.ScmErrorReply);

    private static string ScmStatusJson(ScmStatusReply status) =>
        System.Text.Json.JsonSerializer.Serialize(status, ScmJsonContext.Default.ScmStatusReply);

    // ---------------------------------------------------------------- the pane's door

    /// <summary>
    /// The Source Control pane asking. On the host thread inside the browser callback, so the
    /// gather runs inline and git leaves for a pool thread at once; the answer comes back through
    /// RunOnHostThread, because posting to the page is the host thread's business.
    /// </summary>
    private void OnScmRequested(int requestId, IReadOnlyDictionary<string, string> arguments, string body)
    {
        if (
            arguments.TryGetValue("action", out var requestedAction)
            && string.Equals(requestedAction, "browse", StringComparison.OrdinalIgnoreCase)
        )
        {
            var surface = _editorSurface;

            if (surface is null)
            {
                return;
            }

            // Defer modal FolderPicker.Choose off WebView2's WebMessageReceived callback to avoid
            // nested modal message-loop re-entrancy.
            var capturedArgs = new Dictionary<string, string>(arguments, StringComparer.OrdinalIgnoreCase);
            surface.RunOnHostThread(() => DispatchScmRequest(requestId, capturedArgs, body));
            return;
        }

        DispatchScmRequest(requestId, arguments, body);
    }

    private void DispatchScmRequest(int requestId, IReadOnlyDictionary<string, string> arguments, string body)
    {
        ScmGather? gathered = null;
        string? refusal;

        try
        {
            gathered = GatherScm(arguments, body, null, out refusal);
        }

        catch (Exception ex)
        {
            Log.Error("scm: the pane's request could not be gathered", ex);
            refusal = ScmError(ex.Message.Trim());
        }

        if (gathered is null)
        {
            _editorSurface?.ShowScmResult(requestId, refusal ?? ScmError("The request could not be read."));
            return;
        }

        DriveScmFromHost(gathered, json => _editorSurface?.ShowScmResult(requestId, json));
    }

    /// <summary>
    /// Runs the work on a pool thread and the apply back here, and again when the apply asks for
    /// another round - a checkout re-reads the project it just imported into before answering.
    /// </summary>
    private void DriveScmFromHost(ScmGather gathered, Action<string> answer)
    {
        var surface = _editorSurface;
        _ = Task.Run(() =>
        {
            var work = RunScm(gathered);
            var queued = surface?.RunOnHostThread(() =>
            {
                ScmStep step;

                try
                {
                    step = ScmApply(work);
                }

                catch (Exception ex)
                {
                    Log.Error("scm: the apply failed", ex);
                    step = new ScmStep(ScmError(ex.Message.Trim()), null);
                }

                if (step.Next is not null)
                {
                    DriveScmFromHost(step.Next, answer);
                    return;
                }

                answer(step.Json ?? ScmError("Source control did not answer."));
            });

            if (queued != true)
            {
                Log.Info("scm: the answer was dropped, the surface is gone");
            }
        });
    }

    // ---------------------------------------------------------------- the api's door

    /// <summary>
    /// The `scm` route, on the pool thread. The same three steps as the pane's door, with the
    /// two host halves crossed under the door's own budget and busy reply, and the apply
    /// attributed to `by=` so a restore records the caller the way every other write does.
    /// </summary>
    private string AnswerScmFromPool(IReadOnlyDictionary<string, string> query, string body)
    {
        var host = _editorSurface;

        if (host is null)
        {
            return ScmError("The editor is still starting. Try again in a moment.");
        }

        query.TryGetValue("by", out var by);

        ScmGather? gathered = null;
        string? refusal = null;
        var busy = CrossForScm(host, () => AttributedTo(by, () =>
            {
                gathered = GatherScm(query, body, null, out refusal);
                return 0;
            }));

        if (busy is not null)
        {
            return busy;
        }

        if (gathered is null)
        {
            return refusal ?? ScmError("The request could not be read.");
        }

        while (true)
        {
            var work = RunScm(gathered);
            ScmStep? step = null;
            busy = CrossForScm(host, () => step = AttributedTo(by, () => ScmApply(work)));

            if (busy is not null)
            {
                return busy;
            }

            if (step is null)
            {
                return ScmError("Source control did not answer.");
            }

            if (step.Next is null)
            {
                return step.Json ?? ScmError("Source control did not answer.");
            }

            gathered = step.Next;
        }
    }

    /// <summary>
    /// One crossing to the host thread for the route, with the door's bookkeeping: the lane
    /// holder named while the work is on the thread, and the same busy reply every other route
    /// gives when the crossing does not answer in time. Null when the work ran.
    /// </summary>
    private string? CrossForScm(EditorSurface host, Action work)
    {
        var standingBefore = DialogWatch
            .Dialogs()
            .Select(row => row.Window)
            .ToHashSet(StringComparer.Ordinal);
        string? failure = null;

        var crossing = CrossToHost(host, () =>
        {
            _laneHolder = "scm";
            System.Threading.Interlocked.Exchange(ref _laneHeldSince, Environment.TickCount64);

            try
            {
                work();
            }

            catch (Exception ex)
            {
                Log.Error("scm: the host half of the request failed", ex);
                failure = ScmError(ex.Message.Trim());
            }

            finally
            {
                _laneHolder = null;
            }
        });

        if (crossing.Answered)
        {
            return failure;
        }

        if (!crossing.Queued)
        {
            return ScmError(
                "the editor surface has no window to run work on, so nothing was run - "
                    + "the session is shutting down or the surface is being rebuilt"
            );
        }

        var holder = _laneHolder;
        var blocked = AnswerBlockedRequest(
            standingBefore,
            crossing.Done,
            () => failure,
            keep: false,
            out var completed,
            holder,
            holder is null ? 0 : Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince)
        );
        return completed ? failure : Encoding.UTF8.GetString(blocked.Bytes);
    }

    // ---------------------------------------------------------------- step one: gather (host)

    /// <summary>
    /// Everything the request needs from the object model and the change log, read on the host
    /// thread. The actions that only change what is REMEMBERED - settings, forget, browse - act
    /// here, because remembering is a file write and needs no git. Commit's save and export
    /// happen here too: they are host work that must precede the git work, and nothing sits
    /// between them and the request. Null with a refusal when the request cannot proceed.
    /// </summary>
    private ScmGather? GatherScm(
        IReadOnlyDictionary<string, string> arguments,
        string body,
        ScmCarry? carry,
        out string? refusal,
        bool commitPrepared = false
    )
    {
        refusal = null;
        arguments.TryGetValue("action", out var action);
        action = action is { Length: > 0 } ? action.Trim() : "status";
        var answersStatus = ActionAnswersStatus(action);

        arguments.TryGetValue("project", out var asked);
        var projectId = ResolveNamedProject(asked, out var complaint) ?? _shownProject;

        if (complaint is not null)
        {
            refusal = ScmError(complaint);
            return null;
        }

        if (string.IsNullOrEmpty(projectId))
        {
            if (!answersStatus)
            {
                refusal = ScmError("No project is open.");
                return null;
            }

            return new ScmGather(
                action,
                string.Empty,
                string.Empty,
                true,
                string.Empty,
                string.Empty,
                false,
                false,
                [],
                [],
                [],
                [],
                new(StringComparer.Ordinal),
                null,
                null,
                null,
                null,
                null,
                null,
                null,
                0,
                [],
                null,
                null,
                false,
                carry
            );
        }

        var display = DisplayFromProjectId(projectId) ?? projectId;
        var unsaved = !projectId.Contains('\\') && !projectId.Contains('/');

        var settings = LoadSyncSettings();
        var choice = settings.For(projectId);
        var folder = choice.Repository;
        var suggested = choice.Folder.Length > 0
            ? choice.Folder
            : unsaved
                ? string.Empty
                : Path.Combine(
                    Path.GetDirectoryName(projectId) ?? string.Empty,
                    Path.GetFileNameWithoutExtension(projectId)
                );

        arguments.TryGetValue("folder", out var askedFolder);

        if (action == "browse")
        {
            // Modal to the editor's own window, like the sync dialog's chooser, and BLOCKING:
            // this is the pane's button, never a harness's.
            askedFolder = FolderPicker.Choose(
                CodePaneTracker.MainWindow(),
                HostText(
                    "ui.vbide.native.dialog.scmFolder",
                    "Keep this project's modules under source control in this folder"
                ),
                folder.Length > 0 ? folder : suggested
            );

            if (askedFolder is null)
            {
                action = "status";
            }
        }

        if (action is "settings" or "browse")
        {
            if (string.IsNullOrWhiteSpace(askedFolder))
            {
                refusal = ScmError("settings needs folder=<path>, the folder to keep this project's modules in");
                return null;
            }

            var full = Path.GetFullPath(askedFolder.Trim());

            // TWO OPEN PROJECTS NEVER SHARE A FOLDER: a true-up export of one would delete the
            // other's modules. Two projects can share a REPOSITORY, under two subfolders.
            foreach (var otherId in _projectNames.Keys)
            {
                if (string.Equals(otherId, projectId, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                var theirs = settings.For(otherId).Repository;

                if (theirs.Length > 0 && SamePath(theirs, full))
                {
                    refusal = ScmError(
                        $"{DisplayFromProjectId(otherId) ?? otherId} already keeps its modules in "
                            + $"{full}; two open projects cannot share a folder, because a true-up export of one "
                            + "would delete the other's modules. Choose a folder of its own, in the same repository if you like."
                    );
                    return null;
                }
            }

            if (!SamePath(folder, full))
            {
                ScmStateFor(projectId).Dispose();
            }

            SaveSyncSettings(settings.With(projectId, choice with { Repository = full }));
            Log.Info($"scm: {display} keeps its modules in {full}");
            folder = full;
        }

        else if (action == "forget")
        {
            SaveSyncSettings(settings.With(projectId, choice with { Repository = string.Empty }));
            ScmStateFor(projectId).Dispose();
            Log.Info($"scm: {display} is no longer under source control here");
            folder = string.Empty;
        }

        arguments.TryGetValue("module", out var module);
        arguments.TryGetValue("ref", out var reference);
        arguments.TryGetValue("message", out var message);
        arguments.TryGetValue("name", out var name);
        arguments.TryGetValue("email", out var email);
        arguments.TryGetValue("url", out var url);
        arguments.TryGetValue("remote", out var remoteName);
        arguments.TryGetValue("limit", out var limitText);
        var limit = int.TryParse(limitText, out var parsedLimit) ? parsedLimit : 0;
        var named = body
            .Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .ToList();

        if (action == "commit" && string.IsNullOrWhiteSpace(message))
        {
            refusal = ScmError("A commit needs a message (message=<text>).");
            return null;
        }

        // THE DIRTY SET IS TAKEN BEFORE THE FLUSH, as HandleSync takes it: the flush that lets
        // the rows read the typing clears the very flag an import refuses by.
        var unwrittenBefore = new HashSet<string>(
            (_editorSurface?.DocumentTable ?? [])
                .Where(doc => doc.Unwritten)
                .Select(doc => $"{(doc.Project ?? string.Empty).ToLowerInvariant()}\0{doc.Module.ToLowerInvariant()}"),
            StringComparer.Ordinal
        );

        // Flush pending Monaco edits into the VBE before checking WorkbookSaved so unsaved
        // keystrokes are reflected in the dirty checks below (checkout/pull must not overwrite them).
        _editorSurface?.FlushEdits();

        var savedHere = false;
        List<ScmLiveModule>? exportedLive = null;

        if (action == "commit" && commitPrepared && folder.Length > 0 && !unsaved)
        {
            // COMMIT IS PRE-FLIGHT (pool), THEN SAVE + EXPORT (here), THEN COMMIT (pool).
            // Running save and TrueUp export only after pre-flight verified git, identity, and no
            // unresolved conflicts ensures a refused commit never clobbers conflict markers on disk.
            if (_settings.ApplyAttributesOnSave)
            {
                ApplyAnnotationsBeforeSave(projectId);
            }

            if (WorkbookSaved(display) == false)
            {
                if (!SaveWorkbookOf(display, out exportedLive, applyAnnotations: false))
                {
                    refusal = ScmError($"{display} could not be saved, so nothing was committed");
                    return null;
                }

                savedHere = true;
            }

            else
            {
                ExportForSourceControl(projectId, out exportedLive);
            }
        }

        // Just saved is clean, whatever the flag says this instant: it flips a beat after the
        // save returns (the toolbar's save re-polls for the same reason), and a commit that had
        // just saved the workbook answered "dirty" from the old value (Access, 2026-09-09).
        var dirty = !savedHere && (WorkbookSaved(display) == false || HasUnwrittenFor(unwrittenBefore, display));
        var inDesignMode = ProjectModeNow() == DesignMode;

        // The live modules, read AFTER anything above rewrote them, and after the typing has
        // reached them. The object model is apartment bound, so this walk is the reason the
        // gather runs here at all; everything after it is strings.
        //
        // THE WHOLE PROJECT ONLY WHEN THE ANSWER NEEDS IT. Pass 1 of commit only checks git
        // identity and conflicts on the pool thread before asking the host to save and export,
        // and Pass 2 reuses the live sources ExportForSourceControl just read when available.
        var oneModuleAtMost = action is "log" or "diff" or "show" or "blame" or "restore" or "open";
        var skipWalkForCommitPreflight = action == "commit" && !commitPrepared;
        var live = new List<ScmLiveModule>();

        if (exportedLive is not null)
        {
            live.AddRange(exportedLive);
        }

        else if (
            folder.Length > 0
            && !unsaved
            && !skipWalkForCommitPreflight
            && !(oneModuleAtMost && string.IsNullOrEmpty(module))
        )
        {
            var walkBegan = Stopwatch.GetTimestamp();
            using var project = FindProjectByDisplayName(projectId);

            if (project is null)
            {
                refusal = ScmError($"{display} is no longer open.");
                return null;
            }

            _editorSurface?.FlushEdits();
            using var components = project.GetObject("VBComponents");
            var count = components?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var component = components!.GetItem(i);
                var componentName = component?.GetString("Name");

                if (
                    component is null
                        || string.IsNullOrEmpty(componentName)
                        || TestRunService.IsEphemeralGeneratedModule(componentName)
                        || (oneModuleAtMost
                            && !string.Equals(componentName, module, StringComparison.OrdinalIgnoreCase))
                )
                {
                    continue;
                }

                live.Add(
                    new ScmLiveModule(
                        componentName,
                        ProjectReader.TypeName(component.GetInt32("Type")),
                        (_editorSurface?.TryGetPendingDocText(componentName, display, out var pendingScm) == true
                            ? pendingScm
                            : ProjectReader.ReadSource(component))
                            ?? string.Empty
                    )
                );
            }

            Log.Info(
                $"scm: {action} gathered {live.Count} of {count} module(s) of {display} in "
                    + $"{(long)Stopwatch.GetElapsedTime(walkBegan).TotalMilliseconds}ms"
            );
        }

        var log = ChangeLogFor(projectId);
        var state = ScmStateFor(projectId);
        var renames = new List<(string From, string To)>();
        var rounds = new List<RoundSummary>();

        if (log is not null)
        {
            foreach (var target in log.RestoreTargets(0, includeOpen: true))
            {
                if (!string.Equals(target.Module, target.NameNow, StringComparison.OrdinalIgnoreCase))
                {
                    renames.Add((target.Module, target.NameNow));
                }
            }

            foreach (var round in log.Rounds(int.MaxValue))
            {
                if (state.LastCommitAt is { } since && round.Ended <= since)
                {
                    continue;
                }

                rounds.Add(
                    new RoundSummary(
                        round.Author,
                        round.Label,
                        [.. round.Entries.Select(entry => (entry.Kind.ToString(), entry.Module, entry.From))]
                    )
                );
            }
        }

        // The other open projects with a repository, for the two questions that cross workbooks:
        // a checkout imports into every project in the same root and refuses if any is dirty.
        var others = new List<ScmOpenProject>();

        foreach (var otherId in _projectNames.Keys)
        {
            if (string.Equals(otherId, projectId, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var theirs = settings.For(otherId).Repository;

            if (theirs.Length == 0)
            {
                continue;
            }

            var otherDisplay = DisplayFromProjectId(otherId) ?? otherId;
            var otherDirty = WorkbookSaved(otherDisplay) == false || HasUnwrittenFor(unwrittenBefore, otherDisplay);
            others.Add(new ScmOpenProject(otherId, otherDisplay, theirs, otherDirty));
        }

        var liveModule = module is { Length: > 0 }
            ? live.Find(one => string.Equals(one.Name, module, StringComparison.OrdinalIgnoreCase))
            : null;
        var liveUnwritten = module is { Length: > 0 }
            && (unwrittenBefore.Contains($"{display.ToLowerInvariant()}\0{module.ToLowerInvariant()}")
                || _editorSurface?.HasUnwritten(module, display)
                == true);

        return new ScmGather(
            action,
            projectId,
            display,
            unsaved,
            folder,
            suggested,
            dirty,
            inDesignMode,
            live,
            renames,
            rounds,
            others,
            unwrittenBefore,
            module,
            reference,
            message,
            name,
            email,
            url,
            remoteName,
            limit,
            named,
            liveModule?.Kind,
            liveModule?.Code,
            liveUnwritten,
            carry,
            commitPrepared
        );
    }

    private static bool HasUnwrittenFor(HashSet<string> unwritten, string projectDisplay)
    {
        var prefix = $"{projectDisplay.ToLowerInvariant()}\0";

        foreach (var entry in unwritten)
        {
            if (entry.StartsWith(prefix, StringComparison.Ordinal))
            {
                return true;
            }
        }

        return false;
    }

    private static bool ActionAnswersStatus(string action) =>
        action is "status"
            or "settings"
            or "forget"
            or "browse"
            or "init"
            or "identity"
            or "remote"
            or "branch"
            or "export"
            or "checkout"
            or "fetch"
            or "pull"
            or "push"
            or "abort";

    private ScmProjectState ScmStateFor(string projectId)
    {
        if (!_scm.TryGetValue(projectId, out var state))
        {
            state = new ScmProjectState();
            _scm[projectId] = state;
        }

        return state;
    }

    private static bool SamePath(string left, string right)
    {
        if (left.Length == 0 || right.Length == 0)
        {
            return left.Length == 0 && right.Length == 0;
        }

        try
        {
            return string.Equals(
                Path
                    .GetFullPath(left)
                    .TrimEnd('\\', '/'),
                Path
                    .GetFullPath(right)
                    .TrimEnd('\\', '/'),
                StringComparison.OrdinalIgnoreCase
            );
        }

        catch (Exception ex) when (ex is ArgumentException or IOException or NotSupportedException)
        {
            return string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
        }
    }

    // ---------------------------------------------------------------- step two: work (pool)

    /// <summary>
    /// A git repository as one request sees it: where it is, how the folder sits inside it, and
    /// - read only when an action asks, because each is a process and most actions never do -
    /// who commits are signed by and where pushes go.
    /// </summary>
    private sealed record ScmRepo(
        GitClient Git,
        string Root,
        string Rel,
        Lazy<ScmIdentityReply?> Identity,
        Lazy<IReadOnlyList<GitRemote>> Remotes
    );

    /// <summary>
    /// The repository root remembered per folder, because `rev-parse --show-toplevel` was a
    /// process on every request and the answer moves only when a repository is made or unmade.
    /// Both doors' pool threads read it.
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> _scmRoots = new(
        StringComparer.OrdinalIgnoreCase
    );

    private static GitResult Git(GitClient git, string directory, TimeSpan deadline, params string[] args) =>
        git
            .RunAsync(directory, args, deadline)
            .GetAwaiter()
            .GetResult();

    /// <summary>
    /// NO COM IN HERE, deliberately: everything it touches is the strings the gather read, the
    /// folder, and git.exe. That is what lets both doors run it off the host thread, and every
    /// git call it makes is bounded by a deadline.
    /// </summary>
    private ScmWork RunScm(ScmGather gathered)
    {
        var began = Stopwatch.GetTimestamp();

        try
        {
            var work = RunScmCore(gathered);
            Log.Info(
                $"scm: {gathered.Action} for {gathered.Display} worked in "
                    + $"{(long)Stopwatch.GetElapsedTime(began).TotalMilliseconds}ms"
            );
            return work;
        }

        catch (Exception ex)
        {
            Log.Error($"scm: {gathered.Action} failed", ex);
            return Answer(gathered, ScmError($"{gathered.Action} failed: {ex.Message.Trim()}"));
        }
    }

    private static ScmWork Answer(ScmGather gathered, string json, string? root = null) =>
        new(gathered, json, ScmFollowUp.None, root, [], [], [], null, null, null, string.Empty);
}
