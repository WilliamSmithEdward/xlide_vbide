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
}
