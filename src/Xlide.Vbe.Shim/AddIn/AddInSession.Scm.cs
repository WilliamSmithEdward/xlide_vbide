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
    private readonly Dictionary<string, ScmProjectState> _scm = [with(StringComparer.OrdinalIgnoreCase)];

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
                [with(StringComparer.Ordinal)],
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
                "Keep this project's modules under source control in this folder",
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
                        ProjectReader.ReadSource(component) ?? string.Empty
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

    private ScmWork RunScmCore(ScmGather g)
    {
        // A value that begins with a dash would reach git as an option rather than as a ref, a
        // name or an address - `checkout --detach` from ref=--detach - so none is let through.
        foreach (var (value, what) in new[]
        {
            (g.Ref, "ref"),
            (g.Name, "name"),
            (g.Email, "email"),
            (g.Url, "url"),
            (g.Remote, "remote")
        })
        {
            if (
                value
                    ?.TrimStart()
                    .StartsWith('-')
                == true
            )
            {
                return Answer(g, ScmError($"{what}= cannot begin with a dash; git would read it as an option"));
            }
        }

        var answersStatus = ActionAnswersStatus(g.Action);
        var git = GitNow();
        var version = git?.Version ?? string.Empty;

        // The states before a repository, in the order the pane draws them.
        if (git is null)
        {
            return answersStatus
                ? Answer(g, ScmStatusJson(BareStatus(g, "noGit", "git.exe was not found", version)))
                : Answer(
                    g,
                    ScmError(
                        "git.exe was not found on PATH or in Git for Windows' folders. Install Git "
                            + "for Windows (git-scm.com/download/win) and try again."
                    )
                );
        }

        if (g.ProjectId.Length == 0)
        {
            return Answer(g, ScmStatusJson(BareStatus(g, "noProject", "No project is open.", version)));
        }

        if (g.Unsaved)
        {
            return answersStatus
                ? Answer(
                    g,
                    ScmStatusJson(
                        BareStatus(
                            g,
                            "unsaved",
                            "save the workbook first: an unsaved workbook has no path and no identity that survives a restart",
                            version
                        )
                    )
                )
                : Answer(g, ScmError($"{g.Display} has never been saved; save it first"));
        }

        if (g.Folder.Length == 0)
        {
            return answersStatus
                ? Answer(
                    g,
                    ScmStatusJson(
                        BareStatus(g, "noFolder", "choose the folder to keep this project's modules in", version)
                    )
                )
                : Answer(
                    g,
                    ScmError(
                        $"{g.Display} is not under source control here; choose a folder first (scm?action=settings&folder=)"
                    )
                );
        }

        // Export needs a folder and nothing else: the folder is written whether or not a
        // repository stands above it, exactly as a save writes it.
        if (g.Action == "export")
        {
            return new ScmWork(
                g,
                string.Empty,
                ScmFollowUp.Export,
                RootOf(git, g.Folder),
                [],
                [],
                [],
                null,
                null,
                null,
                string.Empty
            );
        }

        var root = RootOf(git, g.Folder);
        var detail = g.Carry?.Detail ?? "read";

        if (g.Action == "init")
        {
            if (root is null)
            {
                detail = Initialise(git, g.Folder);
                root = RootOf(git, g.Folder);
            }

            else
            {
                detail = $"{g.Folder} is already inside the repository at {root}";
            }
        }

        if (root is null)
        {
            return answersStatus
                ? Answer(
                    g,
                    ScmStatusJson(
                        BareStatus(
                            g,
                            "noRepository",
                            "This folder is not a git repository yet. Initialize makes it one.",
                            version
                        )
                    )
                )
                : Answer(
                    g,
                    ScmError($"{g.Folder} is not a git repository yet. Initialise one first (scm?action=init).")
                );
        }

        var rel = Path
            .GetRelativePath(root, g.Folder)
            .Replace('\\', '/');

        if (g.Action == "identity")
        {
            if (string.IsNullOrWhiteSpace(g.Name) || string.IsNullOrWhiteSpace(g.Email))
            {
                return Answer(
                    g,
                    ScmError("identity needs name= and email=, the name and address commits are signed with")
                );
            }

            var wroteName = Git(git, root, GitDeadline, "config", "user.name", g.Name.Trim());
            var wroteEmail = Git(git, root, GitDeadline, "config", "user.email", g.Email.Trim());

            if (!wroteName.Ok || !wroteEmail.Ok)
            {
                return Answer(
                    g,
                    ScmError($"the identity could not be written: {(wroteName.Ok ? wroteEmail : wroteName).Words}")
                );
            }

            detail = $"commits here are signed {g.Name.Trim()} <{g.Email.Trim()}>";
        }

        if (g.Action == "remote")
        {
            var address = g.Url?.Trim() ?? string.Empty;

            if (address.Length == 0)
            {
                return Answer(g, ScmError("remote needs url=, the address pushes go to and pulls come from"));
            }

            // origin unless another name is asked for: the remote a first push then sets the
            // upstream to, so the URL typed into the pane is the one Push uses. An existing
            // remote is re-pointed rather than refused, because a wrong paste is the common case.
            var name = g.Remote is { Length: > 0 } asked ? asked.Trim() : "origin";
            var standing = GitRemotes.Parse(Git(git, root, GitDeadline, "remote", "-v").StdOut);
            var exists = standing.Any(one => string.Equals(one.Name, name, StringComparison.Ordinal));
            var wrote = exists
                ? Git(git, root, GitDeadline, "remote", "set-url", name, address)
                : Git(git, root, GitDeadline, "remote", "add", name, address);

            if (!wrote.Ok)
            {
                return Answer(
                    g,
                    ScmError($"the remote could not be {(exists ? "re-pointed" : "added")}: {wrote.Words}")
                );
            }

            detail = exists ? $"{name} now points at {address}" : $"{name} added: {address}";
        }

        var repo = new ScmRepo(
            git,
            root,
            rel,
            new Lazy<ScmIdentityReply?>(() => ReadIdentity(git, root)),
            new Lazy<IReadOnlyList<GitRemote>>(
                () => GitRemotes.Parse(Git(git, root, GitDeadline, "remote", "-v").StdOut)
            )
        );

        switch (g.Action)
        {
            case "log":
                return Answer(g, LogReply(g, repo), root);

            case "diff":
                return Answer(g, DiffReply(g, repo, withText: false), root);

            case "show":
                return Answer(g, DiffReply(g, repo, withText: true), root);

            case "blame":
                return Answer(g, BlameReply(g, repo), root);

            case "restore":
                return RestoreWork(g, repo);

            case "open":
                return OpenWork(g, repo);

            case "pull":
                return PullWork(g, repo);

            case "fetch" or "push":
                {
                    var primary = GitRemotes.Primary(repo.Remotes.Value);

                    if (primary is null)
                    {
                        return Answer(
                            g,
                            ScmError(
                                $"{g.Action} needs a remote, and {root} has none; attach one with the "
                                    + "pane's Add remote, or scm?action=remote&url=<url>"
                            ),
                            root
                        );
                    }

                    // A FIRST PUSH SETS THE UPSTREAM ITSELF. Bare `git push` on a branch with no
                    // upstream stops to ask for `--set-upstream`, which is the one thing a button
                    // cannot answer: origin when there is one, else the only remote there is.
                    string[] args;
                    var hasUpstream =
                        Git(git, root, GitDeadline, "rev-parse", "--abbrev-ref", "--symbolic-full-name", "@{u}").Ok;

                    if (g.Action == "push" && !hasUpstream)
                    {
                        args = ["push", "-u", primary.Name, "HEAD"];
                    }

                    else
                    {
                        args = [g.Action];
                    }

                    var ran = git
                        .RunAsync(root, args, GitRemoteDeadline)
                        .GetAwaiter()
                        .GetResult();

                    if (!ran.Ok)
                    {
                        return Answer(g, ScmError($"{g.Action} failed: {ran.Words}"), root);
                    }

                    detail = ran.Words.Length > 0 ? ran.Words : $"{g.Action}: nothing to report";
                    break;
                }

            case "abort":
                {
                    var aborted = Git(git, root, GitDeadline, "merge", "--abort");

                    if (!aborted.Ok)
                    {
                        return Answer(g, ScmError($"abort failed: {aborted.Words}"), root);
                    }

                    detail = "the merge was aborted";
                    break;
                }

            case "branch":
                {
                    var name = g.Name?.Trim() ?? string.Empty;

                    if (name.Length == 0)
                    {
                        return Answer(g, ScmError("branch needs name=, what to call the new branch"), root);
                    }

                    var valid = Git(git, root, GitDeadline, "check-ref-format", "--branch", name);

                    if (!valid.Ok)
                    {
                        return Answer(
                            g,
                            ScmError(valid.Words.Length > 0 ? valid.Words : $"'{name}' is not a valid branch name"),
                            root
                        );
                    }

                    // CUT FROM THE HEAD AND STAYING ON ITS COMMIT, so nothing is imported and a dirty
                    // workbook is no bar: the modules are what they were, only the branch under them
                    // is new. A first push sets its upstream, as it does for any branch without one.
                    var before = Git(git, root, GitDeadline, "symbolic-ref", "--short", "-q", "HEAD");
                    var from = before.Ok && before.StdOut.Trim().Length > 0 ? before.StdOut.Trim() : "a detached head";
                    var made = Git(git, root, GitDeadline, "checkout", "-b", name);

                    if (!made.Ok)
                    {
                        return Answer(g, ScmError($"the branch could not be made: {made.Words}"), root);
                    }

                    detail = $"{name} is a new branch, cut from {from}; the first push sets its upstream";
                    break;
                }

            case "checkout":
                return CheckoutWork(g, repo);
        }

        // Commit and import read only what they act on - the rows, or the Folder section - and
        // answer the status once they have acted; the full read here was a second one they never
        // used, at seven git processes a time.
        switch (g.Action)
        {
            case "commit":
                return CommitWork(g, repo);

            case "import":
                return ImportWork(g, repo);
        }

        var status = ReadStatus(g, repo, detail);

        switch (g.Action)
        {
            case "undo":
                return UndoWork(g, repo, status);
        }

        // A status after an import carries what the import did; after anything else it is the
        // status, with the detail of what happened.
        if (g.Carry is { Kind: "import" } imported)
        {
            return Answer(
                g,
                System.Text.Json.JsonSerializer.Serialize(
                    new ScmImportReply(imported.Detail, imported.Imported, imported.Skipped, status),
                    ScmJsonContext.Default.ScmImportReply
                ),
                root
            );
        }

        return Answer(g, ScmStatusJson(status), root);
    }

    private static ScmStatusReply BareStatus(ScmGather g, string state, string detail, string version) =>
        new(
            detail,
            g.Display,
            g.ProjectId,
            state,
            g.Folder,
            string.Empty,
            version,
            string.Empty,
            string.Empty,
            string.Empty,
            string.Empty,
            string.Empty,
            0,
            0,
            false,
            g.Dirty,
            null,
            [],
            [],
            [],
            [],
            null,
            string.Empty,
            string.Empty,
            g.SuggestedFolder,
            ScmWords.Covers
        );

    /// <summary>
    /// The repository root above a folder, or null when no repository holds it. A root once
    /// answered is trusted while its `.git` is still there and none has appeared in the folder
    /// itself since - a repository unmade, or one made in the folder by this product's own
    /// Initialize or by hand, is what changes the answer, and either shows in one of those two
    /// places. A repository made by hand at a level BETWEEN the folder and its root would not,
    /// which is a nesting nothing here makes and a case the next restart puts right.
    /// </summary>
    private string? RootOf(GitClient git, string folder)
    {
        if (!Directory.Exists(folder))
        {
            return null;
        }

        if (
            _scmRoots.TryGetValue(folder, out var remembered)
            && Path.Exists(Path.Combine(remembered, ".git"))
            && (SamePath(remembered, folder) || !Path.Exists(Path.Combine(folder, ".git")))
        )
        {
            return remembered;
        }

        var answered = Git(git, folder, GitDeadline, "rev-parse", "--show-toplevel");

        if (!answered.Ok || answered.StdOut.Trim().Length == 0)
        {
            _scmRoots.TryRemove(folder, out _);
            return null;
        }

        var root = Path.GetFullPath(
            answered.StdOut
                .Trim()
                .Replace('/', '\\')
        );

        if (_scmRoots.Count >= 64)
        {
            _scmRoots.Clear();
        }

        _scmRoots[folder] = root;
        return root;
    }

    private static string Initialise(GitClient git, string folder)
    {
        Directory.CreateDirectory(folder);

        // ON A BRANCH NAMED MAIN. git's own default is still master unless init.defaultBranch says
        // otherwise, and GitHub's is main, which is where a repository made here is most likely
        // headed: a first push from master leaves the developer with a branch GitHub does not
        // treat as the default one. A name the developer configured is theirs, so git's plain
        // init runs when one is set. A git older than 2.28 (2020) has no --initial-branch and
        // refuses the option by name; the plain init, and its own name, is the fallback.
        var configured = Git(git, folder, GitDeadline, "config", "--get", "init.defaultBranch");
        var made = configured.Ok && configured.StdOut.Trim().Length > 0
            ? Git(git, folder, GitDeadline, "init")
            : Git(git, folder, GitDeadline, "init", "--initial-branch=main");

        if (!made.Ok && made.Words.Contains("initial-branch", StringComparison.Ordinal))
        {
            made = Git(git, folder, GitDeadline, "init");
        }

        if (!made.Ok)
        {
            throw new InvalidOperationException($"git init failed: {made.Words}");
        }

        // A module round-trips byte for byte only with autocrlf off: the export writes CRLF and
        // the compare normalises, but a repository that rewrote endings on the way in would show
        // every file as changed to everybody else. An EXISTING repository's configuration is
        // never touched; this runs only in the one just made.
        Git(git, folder, GitDeadline, "config", "core.autocrlf", "false");

        var ignore = Path.Combine(folder, ".gitignore");

        if (!File.Exists(ignore))
        {
            File.WriteAllText(ignore, GitIgnore.Content, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        }

        var head = Git(git, folder, GitDeadline, "symbolic-ref", "--short", "HEAD");
        var branch = head.Ok ? head.StdOut.Trim() : string.Empty;
        return branch.Length > 0
            ? $"initialised a repository in {folder}, on {branch}"
            : $"initialised a repository in {folder}";
    }

    private static ScmIdentityReply? ReadIdentity(GitClient git, string root)
    {
        // One process for both. `--get-regexp` prints every match in the order git reads its
        // files - system, global, then the repository's own - so the last line for a key is the
        // value in force, and exits 1 with neither key set.
        var read = Git(git, root, GitDeadline, "config", "--get-regexp", "^user\\.(name|email)$");
        string? name = null;
        string? email = null;

        foreach (var raw in read.StdOut.Split('\n'))
        {
            var line = raw.TrimEnd('\r');
            var cut = line.IndexOf(' ', StringComparison.Ordinal);

            if (cut <= 0)
            {
                continue;
            }

            var key = line[..cut];
            var value = line[(cut + 1)..].Trim();

            if (key == "user.name")
            {
                name = value;
            }

            else if (key == "user.email")
            {
                email = value;
            }
        }

        return name is { Length: > 0 } && email is { Length: > 0 } ? new ScmIdentityReply(name, email) : null;
    }

    private static string RepoPath(string rel, string file) => rel == "." ? file : $"{rel}/{file}";

    /// <summary>Whether a root-relative path is a file inside the module folder (including @Folder subdirectories).</summary>
    private static bool InFolder(string rel, string path)
    {
        if (rel == ".")
        {
            return true;
        }

        return path.StartsWith($"{rel}/", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Every module file at HEAD directly under the folder: file name to text, header and all.</summary>
    private static Dictionary<string, string> HeadFiles(ScmRepo repo) => HeadSnapshot(repo).Files;

    /// <summary>Reads HEAD's file list and module texts in one ls-tree + cat-file round trip.</summary>
    private static (Dictionary<string, string> Files, HashSet<string> Paths) HeadSnapshot(ScmRepo repo)
    {
        var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var headPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var listed = Git(repo.Git, repo.Root, GitDeadline, "ls-tree", "-r", "--name-only", "HEAD", "--", repo.Rel);

        if (!listed.Ok)
        {
            // An unborn branch has no HEAD, and every module is then an added row.
            return (files, headPaths);
        }

        var wanted = new List<string>();

        foreach (var line in listed.StdOut.Split('\n'))
        {
            var path = line.TrimEnd('\r');

            if (path.Length == 0)
            {
                continue;
            }

            headPaths.Add(path);

            if (!InFolder(repo.Rel, path) || !ModuleSync.IsModuleFileName(Path.GetFileName(path)))
            {
                continue;
            }

            wanted.Add($"HEAD:{path}");
        }

        if (wanted.Count == 0)
        {
            return (files, headPaths);
        }

        var input = Encoding.UTF8.GetBytes(string.Join('\n', wanted) + "\n");
        var batch = repo.Git
            .RunAsync(repo.Root, ["cat-file", "--batch"], GitDeadline, input)
            .GetAwaiter()
            .GetResult();

        foreach (var (request, text) in GitCatFile.ParseBatch(batch.StdOutBytes, wanted))
        {
            // The request is "HEAD:<path>", and a colon is not a separator to Path.GetFileName,
            // so the prefix is cut first: keyed by the request whole, every module read as both
            // deleted and added after the first commit (the suite's first live run, 2026-09-08).
            var path = request[(request.IndexOf(':', StringComparison.Ordinal) + 1)..];
            files[Path.GetFileName(path)] = text;
        }

        return (files, headPaths);
    }

    private static Dictionary<string, string> FolderFiles(string folder)
    {
        var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        foreach (var file in ModuleSyncService.ReadFolder(folder, recursive: true))
        {
            if (file.ReadError is null && ModuleSync.IsModuleFileName(file.FileName))
            {
                files[Path.GetFileName(file.FileName)] = file.Source;
            }
        }

        return files;
    }

    /// <summary>Phase timings for one log line: "status 14ms, rows 8ms, ...".</summary>
    private sealed class ScmLaps
    {
        private readonly StringBuilder _said = new();
        private long _since = Stopwatch.GetTimestamp();

        public void Lap(string what)
        {
            if (_said.Length > 0)
            {
                _said.Append(", ");
            }

            _said
                .Append(what)
                .Append(' ')
                .Append((long)Stopwatch.GetElapsedTime(_since).TotalMilliseconds)
                .Append("ms");
            _since = Stopwatch.GetTimestamp();
        }

        public override string ToString() => _said.ToString();
    }

    private static ScmLastCommitReply? LastCommitReply(GitCommit? last) =>
        last is null
            ? null
            : new ScmLastCommitReply(last.Hash, ShortOf(last.Hash), last.Author, last.When, last.Subject);

    private static ScmRowReply RowOf(ScmRow row) => new(row.Module, row.Kind, row.File, row.Status, row.From);

    /// <summary>The whole picture: git's state, the rows, the folder, the history's head.</summary>
    private static ScmStatusReply ReadStatus(ScmGather g, ScmRepo repo, string detail)
    {
        // Run the independent read-only git and disk probes in parallel so Windows process-spawn
        // latency overlaps instead of stacking serially across seven invocations.
        var laps = new ScmLaps();

        var statusTask = repo.Git.RunAsync(
            repo.Root,
            ["status", "--porcelain=v2", "--branch", "-z", "--", repo.Rel],
            GitDeadline
        );
        var branchesTask = repo.Git.RunAsync(
            repo.Root,
            [
                "for-each-ref",
                $"--format={GitBranches.Format}",
                "refs/heads",
                "refs/remotes"
            ],
            GitDeadline
        );
        var lastCommitRunTask = repo.Git.RunAsync(
            repo.Root,
            [
                "log",
                "-1",
                $"--format={GitArguments.LogFormat}",
                "--name-status",
                "-M",
                "--",
                repo.Rel
            ],
            GitDeadline
        );
        var headFilesTask = Task.Run(() => HeadFiles(repo));
        var folderFilesTask = Task.Run(() => FolderFiles(g.Folder));
        var identityTask = Task.Run(() => repo.Identity.Value);
        var remotesTask = Task.Run(() => repo.Remotes.Value);

        Task
            .WhenAll(
                statusTask,
                branchesTask,
                lastCommitRunTask,
                headFilesTask,
                folderFilesTask,
                identityTask,
                remotesTask
            )
            .GetAwaiter()
            .GetResult();
        laps.Lap("git+folder parallel");

        var state = GitStatus.Parse(statusTask.Result.StdOut);
        var branches = GitBranches.Choices(GitBranches.Parse(branchesTask.Result.StdOut));
        var headFiles = headFilesTask.Result;
        var folderFiles = folderFilesTask.Result;
        var identity = identityTask.Result;
        var primary = GitRemotes.Primary(remotesTask.Result);
        var lastParsed = lastCommitRunTask.Result.Ok ? GitLog.Parse(lastCommitRunTask.Result.StdOut) : [];
        var last = lastParsed.Count == 0 ? null : lastParsed[0];

        var rows = ScmRows.Compute(g.Live, headFiles, g.Renames);
        laps.Lap("rows");
        var outside = ScmRows.Outside(g.Live, folderFiles);
        laps.Lap("outside");
        var conflicts = state.Conflicts
            .Select(path => Path.GetFileName(path))
            .ToArray();

        var word = identity is null ? "noIdentity" : conflicts.Length > 0 ? "conflicted" : "ready";
        Log.Info($"scm: status phases: {laps}");

        return new ScmStatusReply(
            detail,
            g.Display,
            g.ProjectId,
            word,
            g.Folder,
            repo.Root,
            repo.Git.Version,
            state.Head,
            state.Oid ?? string.Empty,
            state.Upstream ?? string.Empty,
            primary?.Name ?? string.Empty,
            primary?.Url ?? string.Empty,
            state.Ahead,
            state.Behind,
            state.UpstreamGone,
            g.Dirty,
            identity,
            [.. rows.Select(RowOf)],
            [.. outside.Select(RowOf)],
            [
                .. branches.Select(
                    branch => new ScmBranchRow(
                        branch.Name,
                        branch.Current,
                        branch.Upstream,
                        branch.Remote ?? string.Empty
                    )
                )
            ],
            conflicts,
            LastCommitReply(last),
            UndoBlocker(state, last),
            CommitMessage.Suggest(g.Rounds),
            g.SuggestedFolder,
            ScmWords.Covers
        );
    }

    /// <summary>
    /// Why the branch head cannot be undone from this pane, or empty when it can. Undo is the
    /// pane's amend - the head goes back one commit and its changes return to the rows - so it
    /// takes only a commit this pane could have made: one that touched this folder, with a parent
    /// to go back to, not a merge, and not yet on the upstream, where undoing it here would only
    /// make the branch diverge. Read with every status, so the pane's button can say why it is
    /// grey rather than refuse when pressed.
    /// </summary>
    private static string UndoBlocker(GitBranchState state, GitCommit? last)
    {
        if (state.Oid is not { Length: > 0 } head)
        {
            return "no commit has been made yet";
        }

        var shortHead = ShortOf(head);

        if (last is null || !string.Equals(last.Hash, head, StringComparison.Ordinal))
        {
            return $"the branch head {shortHead} did not touch this folder; undo it with git";
        }

        // The parents rode the log that read the commit, so this costs no process of its own.
        if (last.Parents.Count == 0)
        {
            return $"{shortHead} is the first commit; there is nothing before it to go back to";
        }

        if (last.Parents.Count > 1)
        {
            return $"{shortHead} is a merge; undo it with git";
        }

        // An upstream whose remote branch is gone prints no counts, and zero ahead would then be
        // a lie: nothing holds the commit any more, and undoing it diverges from nothing.
        if (state.Upstream is { Length: > 0 } upstream && !state.UpstreamGone && state.Ahead == 0)
        {
            return $"{shortHead} is already on {upstream}; undoing it here would only make the branch diverge";
        }

        return string.Empty;
    }

    // ---------------------------------------------------------------- the reads: log, diff, show, blame

    private static string StatusWord(string letter) => letter switch
    {
        "A" => "added",
        "M" => "modified",
        "D" => "deleted",
        "R" => "renamed",
        _ => letter
    };

    private static bool IsModuleSideFile(string fileName) =>
        ModuleSync.IsModuleFileName(fileName)
            || ModuleSync.IsDesignFileName(fileName)
            || ModuleSync.IsSidecarFileName(fileName);

    private static string LogReply(ScmGather g, ScmRepo repo)
    {
        var limit = g.Limit > 0 ? g.Limit : 50;
        var args = new List<string>
        {
            "log",
            $"--format={GitArguments.LogFormat}",
            "--name-status",
            "-M",
            "-n",
            limit.ToString(System.Globalization.CultureInfo.InvariantCulture),
            "--"
        };

        if (g.Module is { Length: > 0 })
        {
            // The module's file, or every file it could be when it is not live any more (both at
            // the folder root and inside @Folder subdirectories).
            var names = g.LiveKind is not null
                ? new[] { ModuleSync.FileNameFor(g.Module, g.LiveKind) }
                :
                [
                    $"{g.Module}.bas",
                    $"{g.Module}.cls",
                    $"{g.Module}.frm"
                ];
            var globPrefix = repo.Rel == "." ? ":(glob)**/" : $":(glob){repo.Rel}/**/";

            foreach (var name in names)
            {
                args.Add(RepoPath(repo.Rel, name));
                args.Add($"{globPrefix}{name}");
            }
        }

        else
        {
            args.Add(repo.Rel);
        }

        var logged = repo.Git
            .RunAsync(repo.Root, args, GitDeadline)
            .GetAwaiter()
            .GetResult();

        if (!logged.Ok)
        {
            return System.Text.Json.JsonSerializer.Serialize(
                new ScmLogReply("no commits yet", []),
                ScmJsonContext.Default.ScmLogReply
            );
        }

        var commits = GitLog
            .Parse(logged.StdOut)
            .Select(
                commit => new ScmCommitRow(
                    commit.Hash,
                    ShortOf(commit.Hash),
                    commit.Author,
                    commit.Email,
                    commit.When,
                    commit.Subject,
                    commit.Body,
                    [
                        .. commit.Files
                            .Where(
                                file => InFolder(repo.Rel, file.Path) && IsModuleSideFile(Path.GetFileName(file.Path))
                            )
                            .Select(file =>
                            {
                                var fileName = Path.GetFileName(file.Path);
                                return new ScmFileRow(ModuleSync.ModuleNameFromFileName(fileName), fileName, StatusWord(file.Status));
                            })
                            .GroupBy(row => row.Module, StringComparer.OrdinalIgnoreCase)
                            .Select(group => group
                                .OrderBy(row => Path
                                    .GetExtension(row.File)
                                    .ToLowerInvariant() switch
                                {
                                    ".bas" or ".cls" or ".frm" => 0,
                                    ".form" => 1,
                                    _ => 2
                                })
                                .First())
                    ]
                )
            )
            .ToArray();

        return System.Text.Json.JsonSerializer.Serialize(
            new ScmLogReply($"{commits.Length} commit(s)", commits),
            ScmJsonContext.Default.ScmLogReply
        );
    }

    /// <summary>The text as the comparison sees it: header off, endings normalised, no trailing newline.</summary>
    private static string Code(string text) =>
        ModuleSync
            .CodeWithoutHeader(text)
            .TrimEnd('\n');

    /// <summary>
    /// A module's file at a ref: its name and text, or null when the ref holds none. The live
    /// kind says which extension to ask for; a module no longer live is looked for under all
    /// three.
    /// </summary>
    private static (string File, string RepoPath, string Text)? FileAtRef(
        ScmGather g,
        ScmRepo repo,
        string module,
        string reference
    )
    {
        var candidates = g.LiveKind is not null
            ? [ModuleSync.FileNameFor(module, g.LiveKind)]
            : new[]
            {
                $"{module}.bas",
                $"{module}.cls",
                $"{module}.frm"
            };

        foreach (var file in candidates)
        {
            var repoPath = RepoPath(repo.Rel, file);
            var shown = Git(repo.Git, repo.Root, GitDeadline, "show", $"{reference}:{repoPath}");

            if (shown.Ok)
            {
                return (file, repoPath, shown.StdOut);
            }
        }

        // Fall back to nested @Folder subdirectories inside repo.Rel.
        var listed = Git(repo.Git, repo.Root, GitDeadline, "ls-tree", "-r", "--name-only", reference, "--", repo.Rel);

        if (listed.Ok)
        {
            var wanted = new HashSet<string>(candidates, StringComparer.OrdinalIgnoreCase);

            foreach (var raw in listed.StdOut.Split('\n'))
            {
                var path = raw.TrimEnd('\r');

                if (path.Length == 0 || !InFolder(repo.Rel, path))
                {
                    continue;
                }

                var leaf = Path.GetFileName(path);

                if (!wanted.Contains(leaf))
                {
                    continue;
                }

                var shown = Git(repo.Git, repo.Root, GitDeadline, "show", $"{reference}:{path}");

                if (shown.Ok)
                {
                    return (leaf, path, shown.StdOut);
                }
            }
        }

        return null;
    }

    /// <summary>The full hash a ref names, or null when it names no commit.</summary>
    private static string? ResolveCommit(ScmRepo repo, string reference)
    {
        var resolved = Git(
            repo.Git,
            repo.Root,
            GitDeadline,
            "rev-parse",
            "--verify",
            "--quiet",
            $"{reference}^{{commit}}"
        );
        return resolved.Ok && resolved.StdOut.Trim().Length > 0 ? resolved.StdOut.Trim() : null;
    }

    private static SyncDiffRow[] DiffRows(string left, string right) =>
    [
        .. ModuleSync
            .Condense(ModuleSync.Diff(left, right))
            .Select(SyncDiffRowFor)
    ];

    private static string DiffReply(ScmGather g, ScmRepo repo, bool withText)
    {
        if (g.Module is not { Length: > 0 })
        {
            return ScmError($"{g.Action} needs module=<name>");
        }

        var reference = g.Ref is { Length: > 0 } ? g.Ref : "HEAD";
        var at = FileAtRef(g, repo, g.Module, reference);

        if (at is null && g.LiveCode is null)
        {
            return ScmError($"no module named {g.Module}, live or at {reference}");
        }

        if (at is null && withText)
        {
            return ScmError($"{g.Module} is not in {reference}");
        }

        var laps = new ScmLaps();
        var left = at is null ? string.Empty : Code(at.Value.Text);
        var right = g.LiveCode is null ? string.Empty : Code(g.LiveCode);
        laps.Lap("code");
        var rows = DiffRows(left, right);
        laps.Lap("rows");
        var detail = at is null
            ? $"{g.Module} is not in {reference}; every line is live"
            : g.LiveCode is null
                ? $"{g.Module} is not in the project; every line is at {reference}"
                : $"{g.Module} at {reference} against the editor";

        var json = withText
            ? System.Text.Json.JsonSerializer.Serialize(
                new ScmTextReply(detail, g.Module, reference, left, rows),
                ScmJsonContext.Default.ScmTextReply
            )
            : System.Text.Json.JsonSerializer.Serialize(
                new ScmDiffReply(detail, g.Module, reference, rows),
                ScmJsonContext.Default.ScmDiffReply
            );
        laps.Lap("json");
        Log.Info($"scm: {g.Action} phases, {rows.Length} row(s): {laps}");
        return json;
    }

    private static string BlameReply(ScmGather g, ScmRepo repo)
    {
        if (g.Module is not { Length: > 0 })
        {
            return ScmError("blame needs module=<name>");
        }

        if (g.LiveCode is null)
        {
            return ScmError($"no module named {g.Module} in {g.Display}");
        }

        var liveLines = ModuleSync
            .NormaliseEol(g.LiveCode)
            .Split('\n').Length;
        var head = ResolveCommit(repo, "HEAD");
        var at = head is null ? null : FileAtRef(g, repo, g.Module, "HEAD");

        if (head is null || at is null)
        {
            return System.Text.Json.JsonSerializer.Serialize(
                new ScmBlameReply(
                    head is null ? "no commits yet" : $"{g.Module} is not committed yet",
                    g.Module,
                    head ?? string.Empty,
                    [],
                    [.. Enumerable.Range(1, liveLines)]
                ),
                ScmJsonContext.Default.ScmBlameReply
            );
        }

        var blamed = Git(repo.Git, repo.Root, GitDeadline, "blame", "--porcelain", "HEAD", "--", at.Value.RepoPath);

        if (!blamed.Ok)
        {
            return ScmError($"blame failed: {blamed.Words}");
        }

        var laps = new ScmLaps();
        var parsed = GitBlame.ParsePorcelain(blamed.StdOut);
        laps.Lap("parse");
        var map = GitBlame.MapToLive(parsed, at.Value.Text, g.LiveCode);
        laps.Lap("map");
        var json = System.Text.Json.JsonSerializer.Serialize(
            new ScmBlameReply(
                $"{map.Lines.Count} committed line(s), {map.Uncommitted.Count} not",
                g.Module,
                head,
                [
                    .. map.Lines.Select(
                        line => new ScmBlameRow(
                            line.Line,
                            line.Hash,
                            line.ShortHash,
                            line.Author,
                            line.When,
                            line.Summary
                        )
                    )
                ],
                [.. map.Uncommitted]
            ),
            ScmJsonContext.Default.ScmBlameReply
        );
        laps.Lap("json");
        Log.Info($"scm: blame phases for {parsed.Count} line(s): {laps}");
        return json;
    }

    // ---------------------------------------------------------------- the writes' pool halves

    private static ScmWork CommitWork(ScmGather g, ScmRepo repo)
    {
        if (repo.Identity.Value is null)
        {
            return Answer(
                g,
                g.CommitPrepared
                    ? ScmStatusJson(ReadStatus(g, repo, "set the name and email commits are signed with first"))
                    : ScmError("set the name and email commits are signed with first"),
                repo.Root
            );
        }

        // Only what the commit needs before it acts: the merge state, and the rows. The status
        // it answers afterwards reads everything else once.
        var state = GitStatus.Parse(
            Git(repo.Git, repo.Root, GitDeadline, "status", "--porcelain=v2", "--branch", "-z", "--", repo.Rel).StdOut
        );

        if (state.Conflicts.Count > 0)
        {
            return Answer(
                g,
                ScmError("the folder has unresolved conflicts; resolve them, or Abort the merge, then commit"),
                repo.Root
            );
        }

        // Pre-flight passed (git, repo, identity, and no conflicts). Now let the host thread save
        // and TrueUp-export the workbook before staging and committing on the second pass.
        if (!g.CommitPrepared)
        {
            return new ScmWork(
                g,
                string.Empty,
                ScmFollowUp.PrepareCommit,
                repo.Root,
                [],
                [],
                [],
                null,
                null,
                null,
                string.Empty
            );
        }

        var (headFiles, headPaths) = HeadSnapshot(repo);
        var rows = ScmRows
            .Compute(g.Live, headFiles, g.Renames)
            .Select(RowOf)
            .ToArray();
        var chosen = new List<ScmRowReply>();
        var skipped = new List<ScmSkippedReply>();

        if (g.Named.Count == 0)
        {
            chosen.AddRange(rows);
        }

        else
        {
            foreach (var name in g.Named)
            {
                var row = Array.Find(rows, one => string.Equals(one.Module, name, StringComparison.OrdinalIgnoreCase));

                if (row is null)
                {
                    skipped.Add(new ScmSkippedReply(name, "no change against the branch head"));
                }

                else
                {
                    chosen.Add(row);
                }
            }
        }

        if (chosen.Count == 0)
        {
            return Answer(
                g,
                ScmError(
                    rows.Length == 0
                        ? "nothing to commit: every module matches the branch head"
                        : "nothing to commit: none of the named modules has changed"
                ),
                repo.Root
            );
        }

        // The files a row stands for: its code file, the earlier name's file for a rename, and a
        // form's design and sidecar beside its .frm (at the root or in @Folder subdirectories).
        // Only what exists on disk or in HEAD is named to git; a path it knows nothing about is an
        // error, not a no-op.
        var diskByLeaf = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

        if (Directory.Exists(g.Folder))
        {
            var dirs = new Stack<string>();
            dirs.Push(g.Folder);

            while (dirs.Count > 0)
            {
                var currentDir = dirs.Pop();
                IEnumerable<string> entries;

                try
                {
                    entries = Directory.EnumerateFileSystemEntries(currentDir);
                }

                catch (Exception)
                {
                    continue;
                }

                foreach (var entry in entries)
                {
                    var name = Path.GetFileName(entry);

                    if (string.IsNullOrEmpty(name) || name.StartsWith('.'))
                    {
                        continue;
                    }

                    FileAttributes attrs;

                    try
                    {
                        attrs = File.GetAttributes(entry);
                    }

                    catch (Exception)
                    {
                        continue;
                    }

                    if ((attrs & FileAttributes.Directory) != 0)
                    {
                        if (
                            (attrs & FileAttributes.ReparsePoint) == 0
                            && !ModuleSync.SkippedScanDirectories.Contains(name)
                        )
                        {
                            dirs.Push(entry);
                        }

                        continue;
                    }

                    var relPath = Path
                        .GetRelativePath(g.Folder, entry)
                        .Replace('\\', '/');

                    if (!diskByLeaf.TryGetValue(name, out var list))
                    {
                        list = [];
                        diskByLeaf[name] = list;
                    }

                    list.Add(relPath);
                }
            }
        }

        var headByLeaf = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

        foreach (var hp in headPaths)
        {
            if (!InFolder(repo.Rel, hp))
            {
                continue;
            }

            var leaf = Path.GetFileName(hp);

            if (!headByLeaf.TryGetValue(leaf, out var list))
            {
                list = [];
                headByLeaf[leaf] = list;
            }

            list.Add(hp);
        }

        var paths = new List<string>();

        void Name(string file)
        {
            if (diskByLeaf.TryGetValue(file, out var diskMatches))
            {
                foreach (var relPath in diskMatches)
                {
                    var repoPath = RepoPath(repo.Rel, relPath);

                    if (!paths.Contains(repoPath, StringComparer.OrdinalIgnoreCase))
                    {
                        paths.Add(repoPath);
                    }
                }
            }

            if (headByLeaf.TryGetValue(file, out var headMatches))
            {
                foreach (var hp in headMatches)
                {
                    if (!paths.Contains(hp, StringComparer.OrdinalIgnoreCase))
                    {
                        paths.Add(hp);
                    }
                }
            }
        }

        foreach (var row in chosen)
        {
            var isForm = string.Equals(row.Kind, "userform", StringComparison.OrdinalIgnoreCase);
            Name(row.File);

            if (row.From is { Length: > 0 })
            {
                var oldFile = ModuleSync.FileNameFor(row.From, row.Kind);
                Name(oldFile);

                if (isForm)
                {
                    Name(Path.ChangeExtension(oldFile, ".frx"));
                    Name(ModuleSync.DesignFileNameFor(row.From));
                }
            }

            if (isForm)
            {
                Name(Path.ChangeExtension(row.File, ".frx"));
                Name(ModuleSync.DesignFileNameFor(row.Module));
            }
        }

        if (paths.Count == 0)
        {
            return Answer(
                g,
                ScmError("nothing to commit: none of the chosen rows has a file in the folder"),
                repo.Root
            );
        }

        var added = repo.Git
            .RunAsync(repo.Root, ["add", "-A", "--", .. paths], GitDeadline)
            .GetAwaiter()
            .GetResult();

        if (!added.Ok)
        {
            return Answer(g, ScmError($"git add failed: {added.Words}"), repo.Root);
        }

        var committed = repo.Git
            .RunAsync(
                repo.Root,
                [
                    "commit",
                    "--only",
                    "-m",
                    g.Message!.Trim(),
                    "--",
                    .. paths
                ],
                GitDeadline
            )
            .GetAwaiter()
            .GetResult();

        if (!committed.Ok)
        {
            return Answer(g, ScmError($"git commit failed: {committed.Words}"), repo.Root);
        }

        var hash = ResolveCommit(repo, "HEAD") ?? string.Empty;
        var after = ReadStatus(g, repo, $"committed {chosen.Count} module(s) as {ShortOf(hash)}");
        var json = System.Text.Json.JsonSerializer.Serialize(
            new ScmCommitReply(
                after.Detail,
                hash,
                ShortOf(hash),
                [.. chosen.Select(row => row.Module)],
                [.. skipped],
                after
            ),
            ScmJsonContext.Default.ScmCommitReply
        );

        return new ScmWork(g, json, ScmFollowUp.Committed, repo.Root, [], [], [], null, null, hash, after.Detail);
    }

    private static ScmWork UndoWork(ScmGather g, ScmRepo repo, ScmStatusReply status)
    {
        if (status.Conflicts.Length > 0)
        {
            return Answer(
                g,
                ScmError("the folder has unresolved conflicts; resolve them, or Abort the merge, then undo"),
                repo.Root
            );
        }

        if (status.UndoBlocked.Length > 0)
        {
            return Answer(g, ScmError($"nothing to undo: {status.UndoBlocked}"), repo.Root);
        }

        var head = status.Head;
        var subject = status.LastCommit?.Subject ?? string.Empty;

        // The whole message, subject and body, for the box: the commit is about to be gone, and
        // its words are what the next attempt most likely starts from.
        var message = Git(repo.Git, repo.Root, GitDeadline, "log", "-1", "--format=%B", "HEAD").StdOut
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .TrimEnd();

        // A MIXED reset, not a soft one: this pane never shows the index, so leaving the undone
        // commit staged there would be a state only an outside `git status` could see - and the
        // next commit of one row with `--only` would leave the rest of it staged. The folder is
        // untouched; the rows read the live modules against the new head.
        var reset = Git(repo.Git, repo.Root, GitDeadline, "reset", "--mixed", "-q", "HEAD~1");

        if (!reset.Ok)
        {
            return Answer(g, ScmError($"undo failed: {reset.Words}"), repo.Root);
        }

        var after = ReadStatus(g, repo, $"undid {ShortOf(head)}: {subject}; its changes are back in the rows");
        var json = System.Text.Json.JsonSerializer.Serialize(
            new ScmUndoReply(after.Detail, head, ShortOf(head), subject, message, after),
            ScmJsonContext.Default.ScmUndoReply
        );

        return new ScmWork(g, json, ScmFollowUp.Undone, repo.Root, [], [], [], null, null, head, after.Detail);
    }

    private static ScmWork ImportWork(ScmGather g, ScmRepo repo)
    {
        if (!g.InDesignMode)
        {
            return Answer(
                g,
                ScmError(
                    "the project is stopped in the debugger; importing now would reset it. Press Reset, then import again"
                ),
                repo.Root
            );
        }

        var state = GitStatus.Parse(
            Git(repo.Git, repo.Root, GitDeadline, "status", "--porcelain=v2", "--branch", "-z", "--", repo.Rel).StdOut
        );

        if (state.Conflicts.Count > 0)
        {
            return Answer(
                g,
                ScmError("the folder has unresolved conflicts; resolve them, or Abort the merge, then import"),
                repo.Root
            );
        }

        // The Folder section alone: the folder against the live modules, and no git at all.
        var outside = ScmRows
            .Outside(g.Live, FolderFiles(g.Folder))
            .Select(RowOf)
            .ToArray();
        var candidates = outside
            .Where(row => row.Status is "folderNewer" or "missingInProject")
            .ToList();
        var files = new List<string>();
        var skipped = new List<ScmSkippedReply>();

        if (g.Named.Count == 0)
        {
            files.AddRange(candidates.Select(row => row.File));
        }

        else
        {
            foreach (var name in g.Named)
            {
                var row = candidates.Find(one => string.Equals(one.Module, name, StringComparison.OrdinalIgnoreCase));

                if (row is null)
                {
                    skipped.Add(
                        new ScmSkippedReply(
                            name,
                            outside.Any(one => string.Equals(one.Module, name, StringComparison.OrdinalIgnoreCase))
                                ? "the folder has no file for it"
                                : "the folder holds the same text"
                        )
                    );
                }

                else
                {
                    files.Add(row.File);
                }
            }
        }

        if (files.Count == 0 && skipped.Count == 0)
        {
            return Answer(g, ScmError("nothing to import: the folder matches the project"), repo.Root);
        }

        return new ScmWork(
            g,
            string.Empty,
            ScmFollowUp.Import,
            repo.Root,
            files,
            [],
            [.. skipped],
            null,
            null,
            null,
            string.Empty
        );
    }

    private static ScmWork OpenWork(ScmGather g, ScmRepo repo)
    {
        if (g.Module is not { Length: > 0 })
        {
            return Answer(g, ScmError("open needs module=<name> and ref=<commit>"), repo.Root);
        }

        var reference = g.Ref is { Length: > 0 } ? g.Ref : "HEAD";
        var hash = ResolveCommit(repo, reference);

        if (hash is null)
        {
            return Answer(g, ScmError($"{reference} names no commit in {repo.Root}"), repo.Root);
        }

        var at = FileAtRef(g, repo, g.Module, hash);

        if (at is null)
        {
            return Answer(g, ScmError($"{g.Module} is not in {reference}"), repo.Root);
        }

        var detailText = $"opened {g.Module} at {ShortOf(hash)}";
        var json = $"{{\"detail\":\"{System.Text.Json.JsonEncodedText.Encode(detailText)}\"}}";
        return new ScmWork(
            g,
            json,
            ScmFollowUp.Open,
            repo.Root,
            [],
            [],
            [],
            ModuleSync.BodyForImport(at.Value.Text),
            null,
            hash,
            reference
        );
    }

    private static ScmWork RestoreWork(ScmGather g, ScmRepo repo)
    {
        if (g.Module is not { Length: > 0 })
        {
            return Answer(g, ScmError("restore needs module=<name> and ref=<commit>"), repo.Root);
        }

        if (!g.InDesignMode)
        {
            return Answer(
                g,
                ScmError(
                    "the project is stopped in the debugger. Restoring now would reset it and lose "
                        + "the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and restore again"
                ),
                repo.Root
            );
        }

        var reference = g.Ref is { Length: > 0 } ? g.Ref : "HEAD";
        var hash = ResolveCommit(repo, reference);

        if (hash is null)
        {
            return Answer(g, ScmError($"{reference} names no commit in {repo.Root}"), repo.Root);
        }

        var at = FileAtRef(g, repo, g.Module, hash);

        if (at is null)
        {
            return Answer(g, ScmError($"{g.Module} is not in {reference}"), repo.Root);
        }

        // The import's own body, one terminator short of the file, so a restored module has the
        // lines the commit's module had and not an empty one more.
        var kind = g.LiveKind ?? ModuleSync.ClassifyFile(at.Value.File, at.Value.Text);
        return new ScmWork(
            g,
            string.Empty,
            ScmFollowUp.Restore,
            repo.Root,
            [],
            [],
            [],
            ModuleSync.BodyForImport(at.Value.Text),
            kind,
            hash,
            reference
        );
    }

    private ScmWork CheckoutWork(ScmGather g, ScmRepo repo)
    {
        if (g.Ref is not { Length: > 0 })
        {
            return Answer(g, ScmError("checkout needs ref=<branch or commit>"), repo.Root);
        }

        if (!g.InDesignMode)
        {
            return Answer(
                g,
                ScmError(
                    "the project is running or stopped at a break; importing into it would reset "
                        + "the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and checkout again"
                ),
                repo.Root
            );
        }

        // Refused over unsaved work, the way git refuses a checkout over uncommitted work: the
        // checkout imports into every open project in this repository, and an import over a
        // dirty workbook would carry the folder over edits nobody has saved.
        if (g.Dirty)
        {
            return Answer(
                g,
                ScmError(
                    $"{g.Display} has unsaved changes; save it first, because the checkout imports the "
                        + "branch's modules into it"
                ),
                repo.Root
            );
        }

        var sharing = new List<ScmOpenProject>();

        foreach (var other in g.Others)
        {
            var theirRoot = RootOf(repo.Git, other.Repository);

            if (theirRoot is null || !SamePath(theirRoot, repo.Root))
            {
                continue;
            }

            if (other.Dirty)
            {
                return Answer(
                    g,
                    ScmError(
                        $"{other.Display} shares this repository and has unsaved changes; save it first, "
                            + "because the checkout imports the branch's modules into it too"
                    ),
                    repo.Root
                );
            }

            sharing.Add(other);
        }

        var (args, refusal) = CheckoutArgs(repo, g.Ref.Trim());

        if (refusal is not null)
        {
            return Answer(g, ScmError(refusal), repo.Root);
        }

        var switched = repo.Git
            .RunAsync(repo.Root, args, GitDeadline)
            .GetAwaiter()
            .GetResult();

        if (!switched.Ok)
        {
            return Answer(g, ScmError($"checkout failed: {switched.Words}"), repo.Root);
        }

        var projects = new List<ScmOpenProject> { new(g.ProjectId, g.Display, g.Folder, g.Dirty) };
        projects.AddRange(sharing);
        return new ScmWork(
            g,
            string.Empty,
            ScmFollowUp.Checkout,
            repo.Root,
            [],
            projects,
            [],
            null,
            null,
            null,
            switched.Words.Length > 0 ? switched.Words : $"checked out {g.Ref.Trim()}"
        );
    }

    /// <summary>
    /// Pull has a checkout's shape: refused over a dirty workbook, git, then an import into every
    /// open project the repository holds. It HAS to import rather than report: the folder a pull
    /// moves on is what a save's true-up export writes the project's text over, so a pull left
    /// unimported was undone by the next save and the reversal offered as a commit (found by
    /// reading, 2026-09-09; the button had promised the import from the start). Divergent
    /// branches merge (`--no-rebase`), because the conflicted state and Abort are the merge's,
    /// and git refuses a divergent pull outright until told which; a pull that stops on a
    /// conflict answers that state rather than an error, which is what the pane draws Abort from.
    /// </summary>
    private ScmWork PullWork(ScmGather g, ScmRepo repo)
    {
        if (!g.InDesignMode)
        {
            return Answer(
                g,
                ScmError(
                    "the project is running or stopped at a break; importing into it would reset "
                        + "the run, so nothing was touched. Press Reset in the editor, or POST command?name=reset, and pull again"
                ),
                repo.Root
            );
        }

        var primary = GitRemotes.Primary(repo.Remotes.Value);

        if (primary is null)
        {
            return Answer(
                g,
                ScmError(
                    $"pull needs a remote, and {repo.Root} has none; attach one with the "
                        + "pane's Add remote, or scm?action=remote&url=<url>"
                ),
                repo.Root
            );
        }

        if (g.Dirty)
        {
            return Answer(
                g,
                ScmError(
                    $"{g.Display} has unsaved changes; save it first, because the pull imports what "
                        + "it brings into the project"
                ),
                repo.Root
            );
        }

        var sharing = new List<ScmOpenProject>();

        foreach (var other in g.Others)
        {
            var theirRoot = RootOf(repo.Git, other.Repository);

            if (theirRoot is null || !SamePath(theirRoot, repo.Root))
            {
                continue;
            }

            if (other.Dirty)
            {
                return Answer(
                    g,
                    ScmError(
                        $"{other.Display} shares this repository and has unsaved changes; save it first, "
                            + "because the pull imports what it brings into it too"
                    ),
                    repo.Root
                );
            }

            sharing.Add(other);
        }

        var before = ResolveCommit(repo, "HEAD");
        var ran = repo.Git
            .RunAsync(repo.Root, ["pull", "--no-rebase"], GitRemoteDeadline)
            .GetAwaiter()
            .GetResult();

        // The merge's words are on stdout - "Fast-forward", "CONFLICT (content)", "Already up to
        // date" - and the fetch's on stderr, which is what Words prefers; a pull is about the
        // merge, so its stdout comes first and stderr is the fallback for a fetch that failed.
        var said = ran.StdOut.Trim().Length > 0 ? ran.StdOut.Trim() : ran.Words;

        if (!ran.Ok)
        {
            var stopped = ReadStatus(g, repo, said);
            return stopped.Conflicts.Length > 0
                ? Answer(g, ScmStatusJson(stopped), repo.Root)
                : Answer(g, ScmError($"pull failed: {ran.Words}"), repo.Root);
        }

        var words = said.Length > 0 ? said : "pull: nothing to report";

        if (string.Equals(before, ResolveCommit(repo, "HEAD"), StringComparison.Ordinal))
        {
            return Answer(g, ScmStatusJson(ReadStatus(g, repo, words)), repo.Root);
        }

        var projects = new List<ScmOpenProject> { new(g.ProjectId, g.Display, g.Folder, g.Dirty) };
        projects.AddRange(sharing);
        return new ScmWork(g, string.Empty, ScmFollowUp.Checkout, repo.Root, [], projects, [], null, null, null, words);
    }

    /// <summary>
    /// What `git checkout` is given for the ref the pane or the route named. A local branch, a
    /// commit or a tag goes as it is. A branch only a remote has - named as the select names it,
    /// `origin/feature`, or bare as `feature` when exactly one remote has it - is checked out as
    /// a NEW local branch tracking it, said explicitly because `git checkout origin/feature`
    /// would check the commit out detached, and the bare name's do-what-I-mean fails as soon as
    /// two remotes hold the name.
    /// </summary>
    private static (string[] Args, string? Refusal) CheckoutArgs(ScmRepo repo, string wanted)
    {
        if (Git(repo.Git, repo.Root, GitDeadline, "show-ref", "--verify", "--quiet", $"refs/heads/{wanted}").Ok)
        {
            return (["checkout", wanted], null);
        }

        var tracking = GitBranches.Parse(
            Git(
                repo.Git,
                repo.Root,
                GitDeadline,
                "for-each-ref",
                $"--format={GitBranches.Format}",
                "refs/remotes"
            ).StdOut
        );
        var exact = tracking.FirstOrDefault(
            one => one.Remote is not null && string.Equals(one.Ref, wanted, StringComparison.Ordinal)
        );

        if (exact is not null)
        {
            return (["checkout", "-b", exact.Name, "--track", exact.Ref], null);
        }

        var bare = tracking
            .Where(one => one.Remote is not null && string.Equals(one.Name, wanted, StringComparison.Ordinal))
            .ToList();

        if (bare.Count == 1)
        {
            return (
                [
                    "checkout",
                    "-b",
                    bare[0].Name,
                    "--track",
                    bare[0].Ref
                ],
                null
            );
        }

        if (bare.Count > 1)
        {
            return (
                [],
                $"{wanted} is a branch on {bare.Count} remotes ({string.Join(", ", bare.Select(one => one.Ref))}); "
                    + "name the one to track"
            );
        }

        return (["checkout", wanted], null);
    }

    // ---------------------------------------------------------------- step three: apply (host)

    /// <summary>
    /// The host half after git: writes into the project, tabs, the watcher, and the answer. An
    /// action that changed the project asks for another round, so the status it answers is the
    /// one the pane will draw.
    /// </summary>
    private ScmStep ScmApply(ScmWork work)
    {
        var g = work.Gather;

        if (
            work.Root is not null
                && g.Folder.Length > 0
                && g.ProjectId.Length > 0
                && LoadSyncSettings().For(g.ProjectId).Repository is { Length: > 0 } named
                && SamePath(named, g.Folder)
        )
        {
            // Read again, not taken from the gather: a forget can land while the round is out with
            // git, and a watcher armed for the folder it gathered would hold that folder, and stamp
            // the page for it, until the workbook closed.
            EnsureScmWatch(g.ProjectId, work.Root, g.Folder);
        }

        switch (work.FollowUp)
        {
            case ScmFollowUp.PrepareCommit:
                {
                    var again = new Dictionary<string, string>(StringComparer.Ordinal)
                    {
                        ["action"] = "commit",
                        ["project"] = g.ProjectId,
                        ["message"] = g.Message ?? string.Empty
                    };
                    var namedBody = g.Named.Count > 0 ? string.Join('\n', g.Named) : string.Empty;
                    var next = GatherScm(again, namedBody, null, out var refusal, commitPrepared: true);
                    return next is not null
                        ? new ScmStep(null, next)
                        : new ScmStep(refusal ?? ScmError("The commit could not be prepared."), null);
                }

            case ScmFollowUp.Committed:
                {
                    var state = ScmStateFor(g.ProjectId);
                    state.LastCommitAt = DateTimeOffset.UtcNow;
                    Log.Info($"scm: {g.Display} {work.Detail}");
                    _editorSurface?.ShowScmStamp(++_scmStamp);
                    return new ScmStep(work.Json, null);
                }

            case ScmFollowUp.Undone:
                {
                    // The commit time stays where it was: the rounds behind the undone commit are
                    // spoken for by its message, which the reply carries for the box, and the rounds
                    // since it are still the ones a fresh suggestion should name.
                    Log.Info($"scm: {g.Display} {work.Detail}");
                    _editorSurface?.ShowScmStamp(++_scmStamp);
                    return new ScmStep(work.Json, null);
                }

            case ScmFollowUp.Export:
                {
                    var detail = ExportForSourceControl(g.ProjectId) ?? "nothing to export";
                    return new ScmStep(null, ReGather(g, new ScmCarry("status", detail, [], [])));
                }

            case ScmFollowUp.Import:
                {
                    var (imported, skipped) = ImportFromFolder(
                        g.ProjectId,
                        g.Display,
                        g.Folder,
                        work.Files,
                        g.UnwrittenBefore
                    );
                    skipped.AddRange(work.Skipped);
                    var detail = $"imported {imported.Count}, skipped {skipped.Count}";
                    Log.Info($"scm: {g.Display} {detail}");
                    _editorSurface?.ShowScmStamp(++_scmStamp);
                    return new ScmStep(null, ReGather(g, new ScmCarry("import", detail, [.. imported], [.. skipped])));
                }

            case ScmFollowUp.Checkout:
                {
                    var said = new StringBuilder(work.Detail);

                    if (ProjectModeNow() != DesignMode)
                    {
                        said.Append("; skipped import because code is running or paused in the debugger");
                    }

                    else
                    {
                        foreach (var project in work.Projects)
                        {
                            var (imported, skipped) = ImportFromFolder(
                                project.ProjectId,
                                project.Display,
                                project.Repository,
                                null,
                                g.UnwrittenBefore,
                                ImportMode.TrueUpStandardClass
                            );
                            said
                                .Append("; imported ")
                                .Append(imported.Count)
                                .Append(" into ")
                                .Append(project.Display);

                            if (skipped.Count > 0)
                            {
                                said
                                    .Append(" (")
                                    .Append(skipped.Count)
                                    .Append(" skipped)");
                            }
                        }
                    }

                    Log.Info($"scm: {said}");
                    _editorSurface?.ShowScmStamp(++_scmStamp);
                    return new ScmStep(null, ReGather(g, new ScmCarry("status", said.ToString(), [], [])));
                }

            case ScmFollowUp.Restore:
                return new ScmStep(RestoreFromRef(g, work), null);

            case ScmFollowUp.Open:
                OpenHistoryTab(g, work);
                return new ScmStep(work.Json, null);

            default:
                return new ScmStep(work.Json, null);
        }
    }

    private ScmGather? ReGather(ScmGather g, ScmCarry carry)
    {
        var again = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["action"] = "status",
            ["project"] = g.ProjectId
        };
        return GatherScm(again, string.Empty, carry, out _);
    }

    private void EnsureScmWatch(string projectId, string root, string folder)
    {
        var state = ScmStateFor(projectId);

        if (state.Watch is { } standing && SamePath(standing.Root, root) && SamePath(standing.Folder, folder))
        {
            return;
        }

        state.Watch?.Dispose();
        state.Watch = new ScmWatch(
            root,
            folder,
            () =>
            {
                // On a pool thread here; the stamp is the page's business, so it goes to the host.
                var surface = _editorSurface;
                surface?.RunOnHostThread(() => surface.ShowScmStamp(++_scmStamp));
            }
        );
        Log.Info($"scm: watching {folder} and {root}\\.git");
    }

    /// <summary>Lets go of a closed workbook's watcher and commit time.</summary>
    private void ForgetScmState(IReadOnlyCollection<string> liveProjectIds)
    {
        foreach (var id in _scm.Keys
            .Where(id => !liveProjectIds.Contains(id))
            .ToList())
        {
            _scm[id].Dispose();
            _scm.Remove(id);
            ModuleSyncService.InvalidateExportedHeaders(id);
        }
    }

    private void DisposeScmWatches()
    {
        foreach (var state in _scm.Values)
        {
            state.Dispose();
        }

        _scmRoots.Clear();
    }

    /// <summary>
    /// Writes the folder a project keeps under source control, in true-up mode, through the
    /// built-in planner and the same apply the sync dialog's Export runs. Called from both save
    /// paths and from the pane's Export; nothing to do, and nothing touched, when the project
    /// has no repository. Idempotent: an unchanged module is not written. Answers what it did,
    /// or null when there was no folder to write.
    /// </summary>
    private string? ExportForSourceControl(string? projectId) => ExportForSourceControl(projectId, out _);

    private string? ExportForSourceControl(string? projectId, out List<ScmLiveModule>? liveSnapshot)
    {
        liveSnapshot = null;

        if (string.IsNullOrEmpty(projectId))
        {
            return null;
        }

        var folder = LoadSyncSettings().For(projectId).Repository;

        if (folder.Length == 0)
        {
            return null;
        }

        var began = Stopwatch.GetTimestamp();

        try
        {
            using var project = FindProjectByDisplayName(projectId);

            if (project is null)
            {
                Log.Warn($"scm: {projectId} could not be reached for the export");
                return "the project could not be reached, so the folder was not written";
            }

            _editorSurface?.FlushEdits();
            var display = DisplayFromProjectId(projectId) ?? projectId;
            Directory.CreateDirectory(folder);

            // Phased, because this runs on the host thread on every save of a project under
            // source control: the modules through COM, the folder from disk, the plan, the
            // files written.
            var laps = new ScmLaps();
            var live = ModuleSyncService.ReadLiveModules(project, _controlDefaults, projectId);
            laps.Lap($"read {live.Count} module(s)");
            var layout = ModuleSync.FolderLayoutFrom(LoadSyncSettings().For(projectId).FolderLayout);
            var folderFiles = ModuleSyncService.ReadFolder(folder, recursive: layout == FolderLayout.Folders);
            laps.Lap("folder");
            var plan = ModuleSync.PlanExport(
                projectId,
                display,
                folder,
                live,
                folderFiles,
                ExportMode.TrueUp,
                includeDiffs: false,
                folderLayout: layout
            );
            laps.Lap("plan");
            var chosen = new HashSet<string>(
                plan.Items
                    .Where(item => item.Checked)
                    .Select(item => item.Id),
                StringComparer.Ordinal
            );
            var applied = ApplySyncHeld(
                project,
                plan,
                chosen,
                (component, text, owner) => WriteModule(
                    component,
                    text,
                    owner,
                    hostRewrite: true,
                    keepEveryCharacter: true
                )
            );
            laps.Lap("apply");

            liveSnapshot = [.. live.Select(m => new ScmLiveModule(m.Name, m.Kind, ModuleSync.BodyForImport(m.Source)))];

            var detail = $"exported {display}: {applied.Changed.Count} written, {applied.Removed.Count} removed, "
                + $"{applied.Failed.Count} failed";
            Log.Info(
                $"scm: {detail} in {(long)Stopwatch.GetElapsedTime(began).TotalMilliseconds}ms ({laps})"
                    + (applied.Failed.Count > 0 ? $" ({string.Join("; ", applied.Failed)})" : string.Empty)
            );
            _editorSurface?.ShowScmStamp(++_scmStamp);
            return detail;
        }

        catch (Exception ex)
        {
            Log.Error($"scm: the export of {projectId} failed", ex);
            return $"the export failed: {ex.Message.Trim()}";
        }
    }

    /// <summary>
    /// Reads files from the folder into a project through the same planner and apply the sync
    /// dialog's Import runs, with its unwritten-edits guard, then tells the tree, the engine
    /// and the attributes, exactly as HandleSync does. Null files means every row the plan ticks.
    /// </summary>
    private (List<string> Imported, List<ScmSkippedReply> Skipped) ImportFromFolder(
        string projectId,
        string display,
        string folder,
        List<string>? files,
        HashSet<string> unwrittenBefore,
        ImportMode importMode = ImportMode.UpdateOnly
    )
    {
        var imported = new List<string>();
        var skipped = new List<ScmSkippedReply>();

        using var project = FindProjectByDisplayName(projectId);

        if (project is null)
        {
            skipped.Add(new ScmSkippedReply(display, "the project could not be reached"));
            return (imported, skipped);
        }

        // Snapshot any edits typed while git ran on the pool thread before FlushEdits clears
        // the Unwritten flag, so the guard below never overwrites fresh typing.
        var unwrittenNow = new HashSet<string>(unwrittenBefore, StringComparer.Ordinal);

        foreach (var doc in _editorSurface?.DocumentTable ?? [])
        {
            if (doc.Unwritten)
            {
                unwrittenNow.Add(
                    $"{(doc.Project ?? string.Empty).ToLowerInvariant()}\0{doc.Module.ToLowerInvariant()}"
                );
            }
        }

        _editorSurface?.FlushEdits();
        var layout = ModuleSync.FolderLayoutFrom(LoadSyncSettings().For(projectId).FolderLayout);
        var folderFiles = ModuleSyncService.ReadFolder(folder, recursive: layout == FolderLayout.Folders);
        var designNames = new HashSet<string>(
            folderFiles
                .Where(one => ModuleSync.IsDesignFileName(one.FileName))
                .Select(one => ModuleSync.ModuleNameFromFileName(one.FileName)),
            StringComparer.OrdinalIgnoreCase
        );
        var live = ModuleSyncService.ReadLiveModules(project, _controlDefaults, projectId, designNames);
        var plan = ModuleSync.PlanImport(
            projectId,
            display,
            folder,
            live,
            folderFiles,
            importMode,
            includeDiffs: false,
            folderLayout: layout
        );

        // Chosen by FILE NAME, never by composing an id: the built-in planner's ids are its own
        // business. A form's design row rides with its code file, by module name.
        HashSet<string> chosen;

        if (files is null)
        {
            chosen = new HashSet<string>(
                plan.Items
                    .Where(item => item.Checked)
                    .Select(item => item.Id),
                StringComparer.Ordinal
            );
        }

        else
        {
            var wantedFiles = new HashSet<string>(files, StringComparer.OrdinalIgnoreCase);
            var wantedModules = new HashSet<string>(
                files.Select(ModuleSync.ModuleNameFromFileName),
                StringComparer.OrdinalIgnoreCase
            );
            chosen = new HashSet<string>(
                plan.Items
                    .Where(
                        item => item.Status != SyncStatus.Unchanged
                            && (wantedFiles.Contains(item.FileName)
                                || wantedFiles.Contains(Path.GetFileName(item.FileName))
                                || (item.IsDesign && wantedModules.Contains(item.ModuleName)))
                    )
                    .Select(item => item.Id),
                StringComparer.Ordinal
            );
        }

        var applied = ApplySyncHeld(project, plan, chosen, (component, text, owner) =>
        {
            var guardKey = $"{(DisplayFromProjectId(owner) ?? string.Empty).ToLowerInvariant()}\0{component.ToLowerInvariant()}";

            if (unwrittenNow.Contains(guardKey) || _editorSurface?.HasUnwritten(component, DisplayFromProjectId(owner)) == true)
            {
                return $"{component} was not imported: it held edits you had not written yet, and importing " + "would have replaced them. They are written to the module now - review them, then import again.";
            }

            return WriteModule(component, text, owner, hostRewrite: true, keepEveryCharacter: true);
        });

        imported.AddRange(applied.Changed);

        foreach (var why in applied.Failed.Concat(applied.Skipped))
        {
            var module = files
                ?.Select(ModuleSync.ModuleNameFromFileName)
                .FirstOrDefault(name => why.StartsWith(name, StringComparison.OrdinalIgnoreCase))
                ?? string.Empty;
            skipped.Add(new ScmSkippedReply(module, why));
        }

        if (applied.Changed.Count > 0 || applied.Removed.Count > 0)
        {
            PublishProjects();
            _analysis?.Reanalyse();
            ApplyAnnotationsAfterImport(projectId, applied.Changed);
        }

        Log.Info(
            $"scm: import into {display}: {applied.Changed.Count} changed, {applied.Skipped.Count} skipped, "
                + $"{applied.Removed.Count} removed, {applied.Failed.Count} failed"
        );
        return (imported, skipped);
    }

    /// <summary>
    /// Writes a module's text at a commit into the project through the ordinary module write,
    /// bracketed the way the change log's own restore is, so it lands as a round labelled with
    /// the commit and can itself be restored away. A module the project lacks is re-added when
    /// it is a standard or class module; a form's design is not in the file's code, and a
    /// document cannot be added, so those are refused in words.
    /// </summary>
    private string RestoreFromRef(ScmGather g, ScmWork work)
    {
        var module = g.Module!;
        var text = work.Text ?? string.Empty;
        var shortHash = ShortOf(work.Hash ?? string.Empty);
        var display = DisplayFromProjectId(g.ProjectId);
        var log = ChangeLogFor(g.ProjectId);
        var now = DateTimeOffset.UtcNow;

        // The running round closes first, so the restore lands as a round of its own rather
        // than folding into somebody's edits.
        log?.Close(null, now);

        string did;
        string? why = null;

        if (g.LiveUnwritten || _editorSurface?.HasUnwritten(module, display) == true)
        {
            did = "skipped";
            why = "It holds edits you have not written yet. Save or discard them, then restore again.";
        }

        else
        {
            using var standing = FindComponent(module, g.ProjectId, out _);

            if (standing is null)
            {
                var kind = work.Kind ?? "standard";
                var addKind = kind.ToLowerInvariant() switch
                {
                    "class" => 2,
                    "standard" => 1,
                    _ => 0
                };

                if (addKind == 0)
                {
                    did = "skipped";
                    why =
                        $"{module} is a {kind} and is not in the project; a {kind} cannot be re-added from its code alone.";
                }

                else if (AddComponentCore(addKind, module, display, g.ProjectId, out _) is { } refused)
                {
                    did = "failed";
                    why = refused;
                }

                else
                {
                    var filled = WriteModule(module, text, g.ProjectId, hostRewrite: true);
                    did = filled is null ? "added" : "failed";
                    why = filled;
                }
            }

            else if (ModuleSync.SameText(Code(ProjectReader.ReadSource(standing) ?? string.Empty), Code(text)))
            {
                did = "unchanged";
                why = $"Already holds its text from {shortHash}.";
            }

            else
            {
                var wrote = WriteModule(module, text, g.ProjectId, hostRewrite: true);
                did = wrote is null ? "written" : "failed";
                why = wrote;
            }
        }

        log?.Close($"restore {module} from {shortHash}", DateTimeOffset.UtcNow);
        var detail = $"{module} from {shortHash}: {did}{(why is null ? string.Empty : $" - {why}")}";
        Log.Info($"scm: restore {detail}");
        _editorSurface?.ShowChangesStamp(++_changeStamp);
        _editorSurface?.ShowScmStamp(++_scmStamp);

        return System.Text.Json.JsonSerializer.Serialize(
            new ScmRestoreReply(detail, module, work.Detail, did, why),
            ScmJsonContext.Default.ScmRestoreReply
        );
    }

    // ---------------------------------------------------------------- the past-version tabs

    private void OpenHistoryTab(ScmGather g, ScmWork work)
    {
        var shortHash = ShortOf(work.Hash ?? string.Empty);
        var module = g.Live.Find(one => string.Equals(one.Name, g.Module, StringComparison.OrdinalIgnoreCase))?.Name
            ?? g.Module!;
        var index = _historyTabs.FindIndex(tab => SameHistoryTab(tab, module, g.ProjectId, shortHash));

        if (index < 0)
        {
            _historyTabs.Add(new HistoryTab(module, g.ProjectId, shortHash, work.Detail, work.Text ?? string.Empty));
            index = _historyTabs.Count - 1;
            Log.Info($"history tab: opened {module} @ {shortHash}");
        }

        _lastNativeActive = (_editorSurface?.Module, _shownProject);
        _activeHistoryTab = _historyTabs[index];
        _activeDesignerTab = null;
        _activePqTab = null;
        PublishModules();
    }

    private static bool SameHistoryTab(HistoryTab tab, string module, string projectId, string shortHash) =>
        string.Equals(tab.Module, module, StringComparison.OrdinalIgnoreCase)
            && string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)
            && string.Equals(tab.Short, shortHash, StringComparison.OrdinalIgnoreCase);

    /// <summary>The page clicked a past-version tab: it takes the active slot, and nothing moves underneath.</summary>
    private void ActivateHistoryTab(string module, string? projectDisplay, string face)
    {
        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject ?? string.Empty;
        var shortHash = face[HistoryFacePrefix.Length..];
        var index = _historyTabs.FindIndex(tab => SameHistoryTab(tab, module, projectId, shortHash));

        if (index < 0)
        {
            Log.Info($"history tab: nothing open for {module} @ {shortHash}");
            return;
        }

        _lastNativeActive = (_editorSurface?.Module, _shownProject);
        _activeHistoryTab = _historyTabs[index];
        _activeDesignerTab = null;
        _activePqTab = null;
        PublishModules();
    }

    /// <summary>Closes a past-version tab; closing what is not open changes nothing.</summary>
    private void CloseHistoryTab(string module, string? projectDisplay, string face)
    {
        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject ?? string.Empty;
        var shortHash = face[HistoryFacePrefix.Length..];
        var removed = _historyTabs.RemoveAll(tab => SameHistoryTab(tab, module, projectId, shortHash));

        if (_activeHistoryTab is { } shown && SameHistoryTab(shown, module, projectId, shortHash))
        {
            _activeHistoryTab = null;
        }

        if (removed > 0)
        {
            Log.Info($"history tab: closed {module} @ {shortHash}");
            PublishModules();
        }
    }
}
