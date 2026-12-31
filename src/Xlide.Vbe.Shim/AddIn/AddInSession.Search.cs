using System.Text.RegularExpressions;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    private readonly record struct PlannedSearchReplace(
        string? ProjectId,
        string? ResolvedOwner,
        string? Display,
        string Module,
        string NativeBefore,
        string EffectiveBefore,
        string After,
        IReadOnlyList<Core.Editor.LineDiff> BreakChanges,
        int Count
    );

    private readonly record struct AppliedBreakReplace(
        string Module,
        string? ProjectId,
        string? Display,
        string NativeBefore,
        string EffectiveBefore,
        IReadOnlyList<Core.Editor.LineDiff> BreakChanges
    );

    private void OnSearchRequested(
        int id,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        string scope
    )
    {
        _editorSurface?.FlushEdits();

        var projectId = ResolveSearchProjectId(scope);
        var module = scope is "module" ? _editorSurface?.Module : null;

        _ = RunSearchAsync(
            id,
            query,
            matchCase,
            wholeWord,
            regex,
            codeOnly,
            preserveCase: false,
            scope,
            projectId,
            module,
            replacement: null
        );
    }

    /// <summary>
    /// Replace across a scope: the same search, asked with the replacement, then every match
    /// rewritten through the module it lives in. The engine is the one matcher: it answers
    /// where each match starts and ends and what it becomes, and nothing here matches text
    /// again (#259 - a second matcher in the host could do plain text and nothing else). The
    /// shown module's resync adopts the change the way it adopts any edit made outside the
    /// surface.
    /// </summary>
    private void OnReplaceAllRequested(
        int id,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string scope,
        string replacement,
        SearchReplaceTarget[]? targets = null,
        SearchReplaceTarget[]? excludeTargets = null
    )
    {
        _editorSurface?.FlushEdits();

        if (targets is [{ Line: <= 0 } moduleTarget])
        {
            var singleProjectId = moduleTarget.Project is { Length: > 0 }
                ? ProjectIdFromDisplay(moduleTarget.Project)
                : ResolveSearchProjectId(scope);

            _ = RunReplaceModuleGroupAsync(
                id,
                query,
                matchCase,
                wholeWord,
                regex,
                codeOnly,
                preserveCase,
                singleProjectId,
                moduleTarget,
                replacement,
                excludeTargets
            );
            return;
        }

        var projectId = ResolveSearchProjectId(scope);
        var module = scope is "module" ? _editorSurface?.Module : null;

        _ = RunSearchAsync(
            id,
            query,
            matchCase,
            wholeWord,
            regex,
            codeOnly,
            preserveCase,
            scope,
            projectId,
            module,
            replacement,
            targets,
            excludeTargets
        );
    }

    private void OnReplaceMatchRequested(
        int id,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string scope,
        string replacement,
        SearchReplaceTarget target
    )
    {
        _editorSurface?.FlushEdits();

        var targetProjectId = target.Project is { Length: > 0 }
            ? ProjectIdFromDisplay(target.Project)
            : ResolveSearchProjectId(scope);

        _ = RunReplaceSingleMatchAsync(
            id,
            query,
            matchCase,
            wholeWord,
            regex,
            codeOnly,
            preserveCase,
            targetProjectId,
            target,
            replacement
        );
    }

    private bool MatchesSearchTarget(EngineSearchMatch match, SearchReplaceTarget target)
    {
        if (!string.Equals(match.Module, target.Module, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (target.Line > 0 && (match.Line != target.Line || match.Column != target.Column))
        {
            return false;
        }

        if (string.IsNullOrEmpty(target.Project))
        {
            return true;
        }

        var display = DisplayFromProjectId(match.ProjectId);

        if (string.Equals(display, target.Project, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        var targetId = ProjectIdFromDisplay(target.Project);
        return targetId is not null && string.Equals(match.ProjectId, targetId, StringComparison.OrdinalIgnoreCase);
    }

    private static int CompareLineColumn(int lineA, int colA, int lineB, int colB) =>
        lineA != lineB ? lineA.CompareTo(lineB) : colA.CompareTo(colB);

    private static bool StartsInsideInsertedSpan(
        EngineSearchMatch refreshedMatch,
        int startLine,
        int startCol,
        string insertedText
    )
    {
        var normalized = insertedText
            .Replace("\r\n", "\n")
            .Replace('\r', '\n');
        var repLines = normalized.Split('\n');
        var endLine = startLine + repLines.Length - 1;
        var endCol = repLines.Length == 1 ? startCol + repLines[0].Length : repLines[^1].Length + 1;

        return CompareLineColumn(refreshedMatch.Line, refreshedMatch.Column, startLine, startCol) >= 0
            && CompareLineColumn(refreshedMatch.Line, refreshedMatch.Column, endLine, endCol) < 0;
    }

    private async Task RunReplaceModuleGroupAsync(
        int id,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string? targetProjectId,
        SearchReplaceTarget moduleTarget,
        string replacement,
        SearchReplaceTarget[]? excludeTargets
    )
    {
        try
        {
            var result = _analysis is null
                ? null
                : await _analysis
                    .SearchAsync(
                        "module",
                        targetProjectId,
                        moduleTarget.Module,
                        query,
                        matchCase,
                        wholeWord,
                        regex,
                        codeOnly,
                        preserveCase,
                        replacement,
                        CancellationToken.None
                    )
                    .ConfigureAwait(false);

            var invalid = result?.Invalid ?? false;
            var display = DisplayFromProjectId(targetProjectId) ?? moduleTarget.Project;

            _editorSurface?.RunOnHostThread(() =>
            {
                var matches = result?.Matches ?? [];

                if (excludeTargets is { Length: > 0 })
                {
                    matches = [.. matches.Where(m => !excludeTargets.Any(t => MatchesSearchTarget(m, t)))];
                }

                var replaced = matches.Length > 0 ? ReplaceMatches(matches) : 0;

                if (replaced > 0)
                {
                    _resyncPanePolls = Math.Max(_resyncPanePolls, 2);
                }

                var remainingMatches = replaced > 0
                    ? []
                    : matches
                        .Select(
                            m => new SurfaceSearchMatch(
                                DisplayFromProjectId(m.ProjectId) ?? display,
                                m.Module,
                                m.Line,
                                m.Column,
                                m.Length,
                                m.Preview
                            )
                        )
                        .ToArray();

                _editorSurface?.ShowSearchResults(id, remainingMatches, truncated: false, replaced, invalid, singleModule: moduleTarget.Module, singleProject: display);
            });
        }

        catch (Exception ex)
        {
            Log.Error($"search: module-group replace '{query}' in {moduleTarget.Module} failed", ex);
            _editorSurface?.RunOnHostThread(
                () => _editorSurface?.ShowSearchResults(
                    id,
                    [],
                    truncated: false,
                    replaced: 0,
                    invalid: false,
                    singleModule: moduleTarget.Module,
                    singleProject: moduleTarget.Project
                )
            );
        }
    }

    private async Task RunReplaceSingleMatchAsync(
        int id,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string? targetProjectId,
        SearchReplaceTarget target,
        string replacement
    )
    {
        try
        {
            var result = _analysis is null
                ? null
                : await _analysis
                    .SearchAsync(
                        "module",
                        targetProjectId,
                        target.Module,
                        query,
                        matchCase,
                        wholeWord,
                        regex,
                        codeOnly,
                        preserveCase,
                        replacement,
                        CancellationToken.None
                    )
                    .ConfigureAwait(false);

            var replaced = 0;
            var invalid = result?.Invalid ?? false;
            string? appliedReplacementText = null;

            if (_editorSurface is not null)
            {
                var done = new TaskCompletionSource
                    < (int Count, string? Inserted)
                    > (TaskCreationOptions.RunContinuationsAsynchronously);
                _editorSurface.RunOnHostThread(() =>
                {
                    try
                    {
                        var candidate = (result?.Matches ?? []).FirstOrDefault(m => MatchesSearchTarget(m, target));
                        var didReplace = candidate is not null ? ReplaceMatches([candidate]) : 0;

                        if (didReplace > 0)
                        {
                            _resyncPanePolls = Math.Max(_resyncPanePolls, 2);
                        }

                        done.TrySetResult((didReplace, candidate?.Replacement ?? replacement));
                    }

                    catch (Exception ex)
                    {
                        done.TrySetException(ex);
                    }
                });
                (replaced, appliedReplacementText) = await done.Task.ConfigureAwait(false);
            }

            var refreshed = _analysis is null
                ? null
                : await _analysis
                    .SearchAsync(
                        "module",
                        targetProjectId,
                        target.Module,
                        query,
                        matchCase,
                        wholeWord,
                        regex,
                        codeOnly,
                        preserveCase: false,
                        replacement: null,
                        CancellationToken.None
                    )
                    .ConfigureAwait(false);

            _editorSurface?.RunOnHostThread(() =>
            {
                refreshed ??= SearchVbeFallback("module", targetProjectId, target.Module, query, matchCase, wholeWord, regex, codeOnly);

                var updatedMatches = refreshed.Matches;

                if (replaced > 0 && appliedReplacementText is { Length: > 0 })
                {
                    updatedMatches = [.. updatedMatches.Where(m => !StartsInsideInsertedSpan(m, target.Line, target.Column, appliedReplacementText))];
                }

                var display = DisplayFromProjectId(targetProjectId) ?? target.Project;
                _editorSurface?.ShowSearchResults(id, [.. updatedMatches.Select(m => new SurfaceSearchMatch(DisplayFromProjectId(m.ProjectId) ?? display, m.Module, m.Line, m.Column, m.Length, m.Preview))], truncated: false, replaced, invalid, singleModule: target.Module, singleProject: display);
            });
        }

        catch (Exception ex)
        {
            Log.Error($"search: single replace '{query}' in {target.Module} failed", ex);
            _editorSurface?.RunOnHostThread(
                () => _editorSurface?.ShowSearchResults(
                    id,
                    [],
                    truncated: false,
                    replaced: 0,
                    invalid: false,
                    singleModule: target.Module,
                    singleProject: target.Project
                )
            );
        }
    }

    private async Task RunSearchAsync(
        int id,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly,
        bool preserveCase,
        string scope,
        string? projectId,
        string? module,
        string? replacement,
        SearchReplaceTarget[]? targets = null,
        SearchReplaceTarget[]? excludeTargets = null
    )
    {
        try
        {
            var result = _analysis is null
                ? null
                : await _analysis
                    .SearchAsync(
                        scope,
                        projectId,
                        module,
                        query,
                        matchCase,
                        wholeWord,
                        regex,
                        codeOnly,
                        preserveCase,
                        replacement,
                        CancellationToken.None
                    )
                    .ConfigureAwait(false);

            // Back to the host thread: replacement drives the object model, and even a plain
            // answer touches the surface. If the engine was unavailable, unseeded, or skipped an
            // ignored project, fall back to searching live VBE modules directly (#495).
            _editorSurface?.RunOnHostThread(
                () =>
                {
                    if (result is null && replacement is null)
                    {
                        result = SearchVbeFallback(
                            scope,
                            projectId,
                            module,
                            query,
                            matchCase,
                            wholeWord,
                            regex,
                            codeOnly
                        );
                    }

                    var matches = result?.Matches ?? [];

                    if (replacement is not null && targets is not null)
                    {
                        matches = [.. matches.Where(m => targets.Any(t => MatchesSearchTarget(m, t)))];
                    }

                    if (replacement is not null && excludeTargets is { Length: > 0 })
                    {
                        matches = [.. matches.Where(m => !excludeTargets.Any(t => MatchesSearchTarget(m, t)))];
                    }

                    var replaced = 0;

                    if (replacement is not null && matches.Length > 0)
                    {
                        replaced = ReplaceMatches(matches);

                        if (replaced > 0)
                        {
                            _resyncPanePolls = Math.Max(_resyncPanePolls, 2);
                        }
                    }

                    // A replace that wrote changes answers with its count and an empty list rather than
                    // the matches it just destroyed; when a replace was refused (`replaced == 0`), preserve
                    // the standing search results so the developer does not lose their match list (#644).
                    _editorSurface?.ShowSearchResults(
                        id,
                        replacement is not null && (replaced > 0 || matches.Length == 0)
                            ? []
                            :
                            [
                                .. matches.Select(
                                    m => new SurfaceSearchMatch(
                                        DisplayFromProjectId(m.ProjectId),
                                        m.Module,
                                        m.Line,
                                        m.Column,
                                        m.Length,
                                        m.Preview
                                    )
                                )
                            ],
                        result?.Truncated ?? false,
                        replaced,
                        result?.Invalid ?? false
                    );

                    Log.Info(
                        $"search: '{query}'{(regex ? " (pattern)" : string.Empty)} in {scope} -> "
                            + (result?.Invalid == true ? "not a pattern" : $"{matches.Length} match(es)")
                            + (replacement is null ? string.Empty : $", {replaced} replaced")
                    );
                }
            );
        }

        catch (Exception ex)
        {
            Log.Error($"search: '{query}' failed", ex);
            _editorSurface?.RunOnHostThread(() => _editorSurface?.ShowSearchResults(id, [], truncated: false));
        }
    }

    /// <summary>
    /// Host-side VBE fallback search used when the analysis engine cannot answer for a scope
    /// (for example while still seeding, after an engine error, or for an ignored project) (#495).
    /// </summary>
    private EngineSearchResult SearchVbeFallback(
        string scope,
        string? projectId,
        string? moduleFilter,
        string query,
        bool matchCase,
        bool wholeWord,
        bool regex,
        bool codeOnly
    )
    {
        if (string.IsNullOrEmpty(query))
        {
            return new([], Truncated: false, Invalid: false);
        }

        if (scope is "project" or "module" && string.IsNullOrEmpty(projectId))
        {
            return new([], Truncated: false, Invalid: false);
        }

        if (scope == "module" && string.IsNullOrEmpty(moduleFilter))
        {
            return new([], Truncated: false, Invalid: false);
        }

        const int MaxMatches = 2000;
        const int MaxFallbackMs = 1500;
        var budget = System.Diagnostics.Stopwatch.StartNew();
        System.Text.RegularExpressions.Regex? pattern = null;

        if (regex || wholeWord)
        {
            var rawPattern = regex ? query : System.Text.RegularExpressions.Regex.Escape(query);

            if (wholeWord)
            {
                var startBoundary = regex || (query.Length > 0 && (char.IsLetterOrDigit(query[0]) || query[0] == '_'));
                var endBoundary = regex || (query.Length > 0 && (char.IsLetterOrDigit(query[^1]) || query[^1] == '_'));
                rawPattern =
                    $"{(startBoundary ? @"\b" : string.Empty)}(?:{rawPattern}){(endBoundary ? @"\b" : string.Empty)}";
            }

            var options = System.Text.RegularExpressions.RegexOptions.CultureInvariant
                | (matchCase
                    ? System.Text.RegularExpressions.RegexOptions.None
                    : System.Text.RegularExpressions.RegexOptions.IgnoreCase);

            try
            {
                pattern = new System.Text.RegularExpressions.Regex(rawPattern, options, TimeSpan.FromMilliseconds(50));
            }

            catch (ArgumentException)
            {
                return new([], Truncated: false, Invalid: true);
            }
        }

        var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var matches = new List<EngineSearchMatch>();
        var truncated = false;

        try
        {
            using var projects = _editor.GetObject("VBProjects");
            var projectCount = projects?.GetInt32("Count") ?? 0;

            for (var p = 1; p <= projectCount && !truncated; p++)
            {
                using var proj = projects!.GetItem(p);

                if (proj is null || proj.GetInt32("Protection") == 1)
                {
                    continue;
                }

                var currentProjectId = ProjectReader.Identity(proj).Id;

                if (
                    scope is "project"
                        or "module"
                        && !string.IsNullOrEmpty(projectId)
                        && !string.Equals(currentProjectId, projectId, StringComparison.OrdinalIgnoreCase)
                )
                {
                    continue;
                }

                ForEachRealComponent(proj, (comp, compName) =>
                {
                    if (truncated)
                    {
                        return;
                    }

                    if (scope == "module" && !string.IsNullOrEmpty(moduleFilter) && !string.Equals(compName, moduleFilter, StringComparison.OrdinalIgnoreCase))
                    {
                        return;
                    }

                    var display = DisplayFromProjectId(currentProjectId);
                    string source;

                    if (_editorSurface?.TryGetPendingDocText(compName, display, out var pendingText) == true)
                    {
                        source = pendingText;
                    }

                    else
                    {
                        using var codeModule = comp.GetObject("CodeModule");
                        var lineCount = codeModule?.GetInt32("CountOfLines") ?? 0;

                        if (lineCount <= 0)
                        {
                            return;
                        }

                        source = codeModule!.GetStringIndexed("Lines", 1, lineCount) ?? string.Empty;
                    }

                    if (source.Length == 0)
                    {
                        return;
                    }

                    var lines = source.Split('\n');

                    for (var lineIdx = 0; lineIdx < lines.Length && !truncated; lineIdx++)
                    {
                        if (budget.ElapsedMilliseconds >= MaxFallbackMs)
                        {
                            truncated = true;
                            break;
                        }

                        var rawLine = lines[lineIdx].TrimEnd('\r');
                        var searchable = codeOnly ? StripStringsAndCommentsForSearch(rawLine) : rawLine;

                        if (pattern is not null)
                        {
                            try
                            {
                                foreach (System.Text.RegularExpressions.Match m in pattern.Matches(searchable))
                                {
                                    if (m.Length == 0)
                                    {
                                        continue;
                                    }

                                    if (matches.Count >= MaxMatches)
                                    {
                                        truncated = true;
                                        break;
                                    }

                                    matches.Add(new EngineSearchMatch(currentProjectId, compName, lineIdx + 1, m.Index + 1, m.Length, rawLine, 0, 0, null));
                                }
                            }

                            catch (System.Text.RegularExpressions.RegexMatchTimeoutException)
                            {
                                truncated = true;
                                break;
                            }
                        }

                        else
                        {
                            var start = 0;

                            while (start < searchable.Length)
                            {
                                var found = searchable.IndexOf(query, start, comparison);

                                if (found < 0)
                                {
                                    break;
                                }

                                if (matches.Count >= MaxMatches)
                                {
                                    truncated = true;
                                    break;
                                }

                                matches.Add(new EngineSearchMatch(currentProjectId, compName, lineIdx + 1, found + 1, query.Length, rawLine, 0, 0, null));
                                start = found + Math.Max(1, query.Length);
                            }
                        }
                    }
                });
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"search: VBE fallback failed ({ex.GetType().Name}: {ex.Message})");
        }

        return new([.. matches], Truncated: truncated, Invalid: false);
    }

    private static string StripStringsAndCommentsForSearch(string line)
    {
        var chars = line.ToCharArray();
        var inString = false;
        var atStatementStart = true;

        for (var i = 0; i < chars.Length; i++)
        {
            var ch = chars[i];

            if (inString)
            {
                chars[i] = '\0';

                if (ch == '"')
                {
                    if (i + 1 < chars.Length && chars[i + 1] == '"')
                    {
                        chars[++i] = '\0';
                    }

                    else
                    {
                        inString = false;
                    }
                }
            }

            else if (ch == '"')
            {
                inString = true;
                atStatementStart = false;
                chars[i] = '\0';
            }

            else if (ch == '\'')
            {
                for (var j = i; j < chars.Length; j++)
                {
                    chars[j] = '\0';
                }

                break;
            }

            else if (
                atStatementStart
                && i + 3 <= chars.Length
                && (chars[i] == 'R' || chars[i] == 'r')
                && (chars[i + 1] == 'E' || chars[i + 1] == 'e')
                && (chars[i + 2] == 'M' || chars[i + 2] == 'm')
                && (i + 3 == chars.Length || char.IsWhiteSpace(chars[i + 3]))
            )
            {
                for (var j = i; j < chars.Length; j++)
                {
                    chars[j] = '\0';
                }

                break;
            }

            else if (ch == ':')
            {
                atStatementStart = true;
            }

            else if (!char.IsWhiteSpace(ch))
            {
                atStatementStart = false;
            }
        }

        return new string(chars);
    }

    /// <summary>
    /// Rewrites every match through <see cref="WriteModule(string, string, string?, bool, bool, bool, bool)"/>,
    /// from the ranges the engine answered.
    ///
    /// Grouped per module and applied in memory from the last match to the first, so a replacement
    /// that adds or removes lines cannot move a match still to be applied. Refuses cleanly while
    /// code is running, validates every modified module up front with <see cref="BreakModeLineEdits"/>
    /// in break mode so VBE never raises a modal reset prompt partway through a multi-module
    /// replace, and refreshes the tab strip and analyzer once after the batch.
    /// </summary>
    private int ReplaceMatches(EngineSearchMatch[] matches)
    {
        _editorSurface?.FlushEdits();

        var mode = ProjectModeNow();

        if (mode != DesignMode && mode != BreakMode)
        {
            Log.Warn("search: replace refused while code is running");
            _editorSurface?.Notify(
                "Replace cannot write while code is running. Break or Reset the run, then try again."
            );
            return 0;
        }

        var planned = new List<PlannedSearchReplace>();
        var anyRequiresReset = false;
        string? resetBlockingModule = null;

        foreach (var group in matches.GroupBy(m => (m.ProjectId, m.Module)))
        {
            try
            {
                using var component = FindComponent(group.Key.Module, group.Key.ProjectId, out var foundOwner);

                if (component is null || ProjectReader.ReadSource(component) is not { } nativeSource)
                {
                    continue;
                }

                var resolvedOwner = foundOwner ?? group.Key.ProjectId;
                var display = DisplayFromProjectId(resolvedOwner);
                var effectiveSource = _editorSurface?.TryGetPendingDocText(
                    group.Key.Module,
                    display,
                    out var pendingText
                )
                    == true
                    ? pendingText
                    : nativeSource;

                var inModule = ApplySearchMatchesInMemory(effectiveSource, group, out var adopted);

                if (inModule == 0)
                {
                    continue;
                }

                var modMode = ProjectModeOf(resolvedOwner);

                if (modMode != DesignMode && modMode != BreakMode)
                {
                    Log.Warn($"search: replace refused because target project '{display}' is running");
                    _editorSurface?.Notify(
                        "Replace cannot write while code is running. Break or Reset the run, then try again."
                    );
                    return 0;
                }

                IReadOnlyList<Core.Editor.LineDiff> breakChanges = [];

                if (modMode == BreakMode)
                {
                    var plan = Core.Editor.BreakModeEditPlan.Plan(nativeSource, adopted);

                    if (plan.Kind == Core.Editor.BreakModeEditKind.RequiresReset)
                    {
                        anyRequiresReset = true;
                        resetBlockingModule ??= group.Key.Module;
                    }

                    else
                    {
                        breakChanges = plan.Changes;
                    }
                }

                planned.Add(
                    new PlannedSearchReplace(
                        group.Key.ProjectId,
                        resolvedOwner,
                        display,
                        group.Key.Module,
                        nativeSource,
                        effectiveSource,
                        adopted,
                        breakChanges,
                        inModule
                    )
                );
            }

            catch (Exception ex)
            {
                Log.Info($"search: could not prepare replacement in {group.Key.Module} ({ex.GetType().Name})");
            }
        }

        if (anyRequiresReset)
        {
            // When every target module is already open/held in EditorSurface, stage the replacement
            // directly into the deferred Break Mode editor buffer instead of clobbering or refusing (#607).
            if (
                _editorSurface is { } surface
                && planned.Count > 0
                && planned.All(item => surface.TextOf(item.Module, item.Display) is not null)
            )
            {
                var deferredReplaced = 0;

                foreach (var item in planned)
                {
                    if (surface.ApplyDeferredHostEdit(item.Module, item.Display, item.After))
                    {
                        deferredReplaced += item.Count;
                    }
                }

                if (deferredReplaced > 0)
                {
                    FinishDeferredBatchRefresh();
                }

                return deferredReplaced;
            }

            Log.Warn($"search: replace refused in break mode ({resetBlockingModule} edit may reset the debugger)");
            _editorSurface?.Notify(
                $"Replace was not applied while stopped: editing '{resetBlockingModule}' would reset the debugger. "
                    + "Reset the run and replace again."
            );
            return 0;
        }

        var replaced = 0;
        var appliedInBreak = new List<AppliedBreakReplace>();

        foreach (var item in planned)
        {
            try
            {
                var ownerId = item.ResolvedOwner ?? item.ProjectId;
                var inBreak = ProjectModeOf(ownerId) == BreakMode;

                if (
                    WriteModule(
                        item.Module,
                        item.After,
                        ownerId,
                        hostRewrite: true,
                        clearUnwritten: true,
                        deferBatchRefresh: true
                    ) is { } refused
                )
                {
                    if (inBreak && appliedInBreak.Count > 0)
                    {
                        using var decliner = DialogWatch.DecliningConfirmations();

                        for (var r = appliedInBreak.Count - 1; r >= 0; r--)
                        {
                            var prev = appliedInBreak[r];

                            try
                            {
                                using var comp = FindComponent(prev.Module, prev.ProjectId, out _);
                                using var codeMod = comp?.GetObject("CodeModule");

                                if (codeMod is not null)
                                {
                                    RollbackBreakModeLines(
                                        codeMod,
                                        prev.BreakChanges,
                                        failedIndex: -1,
                                        deletedCurrent: false
                                    );
                                    var prevKey = WrittenKey(prev.Module, prev.Display);
                                    _writtenModules[prevKey] = prev.NativeBefore;
                                    _breakNativeBaselines[prevKey] = prev.NativeBefore;
                                    _editorSurface?.NoteNativeBaseline(prev.Module, prev.Display, prev.NativeBefore);
                                }
                            }

                            catch (Exception rollbackEx)
                            {
                                Log.Error($"search: could not roll back {prev.Module}", rollbackEx);
                            }

                            if (!string.Equals(prev.EffectiveBefore, prev.NativeBefore, StringComparison.Ordinal))
                            {
                                _editorSurface?.ApplyDeferredHostEdit(prev.Module, prev.Display, prev.EffectiveBefore);
                            }

                            else
                            {
                                _editorSurface?.Sync(
                                    prev.Module,
                                    prev.Display,
                                    prev.NativeBefore,
                                    clearUnwritten: true
                                );
                            }
                        }

                        replaced = 0;
                    }

                    Log.Warn($"search: replace in {item.Module} refused ({refused})");
                    _editorSurface?.Notify(refused);
                    break;
                }

                if (inBreak)
                {
                    appliedInBreak.Add(
                        new AppliedBreakReplace(
                            item.Module,
                            ownerId,
                            item.Display,
                            item.NativeBefore,
                            item.EffectiveBefore,
                            item.BreakChanges
                        )
                    );
                }

                replaced += item.Count;
            }

            catch (Exception ex)
            {
                Log.Info($"search: could not replace in {item.Module} ({ex.GetType().Name})");
            }
        }

        if (replaced > 0)
        {
            FinishDeferredBatchRefresh();
        }

        return replaced;
    }

    private static int ApplySearchMatchesInMemory(
        string beforeSource,
        IEnumerable<EngineSearchMatch> matches,
        out string rewrittenSource
    )
    {
        rewrittenSource = beforeSource;

        if (beforeSource.Length == 0)
        {
            return 0;
        }

        var lines = new List<string>(
            beforeSource
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Replace('\r', '\n')
                .Split('\n')
        );

        var replaced = 0;

        foreach (var match in matches
            .OrderByDescending(m => m.Line)
            .ThenByDescending(m => m.Column))
        {
            var endLine = match.EndLine > 0 ? match.EndLine : match.Line;
            var endColumn = match.EndLine > 0 ? match.EndColumn : match.Column + match.Length;
            var matched = match.Matched;
            var replacement = match.Replacement;

            if (
                matched is null
                || replacement is null
                || match.Line < 1
                || endLine < match.Line
                || endLine > lines.Count
            )
            {
                continue;
            }

            var count = endLine - match.Line + 1;
            var first = lines[match.Line - 1];
            var last = lines[endLine - 1];

            if (match.Column < 1 || match.Column - 1 > first.Length || endColumn < 1 || endColumn - 1 > last.Length)
            {
                continue;
            }

            var head = first[..(match.Column - 1)];
            var tail = last[(endColumn - 1)..];
            var whole = count == 1 ? first : string.Join('\n', lines.GetRange(match.Line - 1, count));
            var standing = whole[head.Length..(whole.Length - tail.Length)];

            if (!string.Equals(standing, matched, StringComparison.Ordinal))
            {
                continue;
            }

            var rewritten = head
                + replacement
                    .Replace("\r\n", "\n", StringComparison.Ordinal)
                    .Replace('\r', '\n')
                + tail;

            if (count == 1 && !rewritten.Contains('\n', StringComparison.Ordinal))
            {
                lines[match.Line - 1] = rewritten;
            }

            else
            {
                lines.RemoveRange(match.Line - 1, count);
                lines.InsertRange(match.Line - 1, rewritten.Split('\n'));
            }

            replaced++;
        }

        if (replaced > 0)
        {
            rewrittenSource = string.Join("\r\n", lines);
        }

        return replaced;
    }
}
