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
            var live = ModuleSyncService.ReadLiveModules(
                project,
                _controlDefaults,
                projectId,
                pendingBodyOverlay: modName => _editorSurface?.TryGetPendingDocText(modName, display, out var pendExp)
                    == true
                    ? pendExp
                    : null
            );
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

        if (ProjectModeOf(projectId) != DesignMode)
        {
            skipped.Add(
                new ScmSkippedReply(
                    display,
                    "the project is stopped in the debugger; importing now would reset it. Press Reset, then import again"
                )
            );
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

        _hostCaretFollow.CancelFollow();
        _pendingIdleNativeCaretSyncAtMs = 0;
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

        _hostCaretFollow.CancelFollow();
        _pendingIdleNativeCaretSyncAtMs = 0;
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
