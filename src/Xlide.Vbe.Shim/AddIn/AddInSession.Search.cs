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
        string replacement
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
            preserveCase,
            scope,
            projectId,
            module,
            replacement
        );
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
        string? replacement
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
                    var replaced = 0;

                    if (replacement is not null && matches.Length > 0)
                    {
                        replaced = ReplaceMatches(matches);

                        if (replaced > 0)
                        {
                            _resyncPanePolls = Math.Max(_resyncPanePolls, 2);
                        }
                    }

                    // A replace answers with its count and an empty list rather than the matches
                    // it just destroyed: re-listing the old previews read as "still matching".
                    _editorSurface?.ShowSearchResults(
                        id,
                        replacement is not null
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

                    using var codeModule = comp.GetObject("CodeModule");
                    var lineCount = codeModule?.GetInt32("CountOfLines") ?? 0;

                    if (lineCount <= 0)
                    {
                        return;
                    }

                    var source = codeModule!.GetStringIndexed("Lines", 1, lineCount) ?? string.Empty;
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

        var planned =
            new List<(
                string? ProjectId,
                string? ResolvedOwner,
                string Module,
                string Before,
                string After,
                int Count
            )>();

        foreach (var group in matches.GroupBy(m => (m.ProjectId, m.Module)))
        {
            try
            {
                using var component = FindComponent(group.Key.Module, group.Key.ProjectId, out var foundOwner);

                if (component is null || ProjectReader.ReadSource(component) is not { } beforeSource)
                {
                    continue;
                }

                var inModule = ApplySearchMatchesInMemory(beforeSource, group, out var adopted);

                if (inModule == 0)
                {
                    continue;
                }

                var resolvedOwner = foundOwner ?? group.Key.ProjectId;

                if (
                    mode == BreakMode
                    && !BreakModeLineEdits(beforeSource, adopted, group.Key.Module, resolvedOwner, out _)
                )
                {
                    Log.Warn($"search: replace refused in break mode ({group.Key.Module} edit may reset the debugger)");
                    _editorSurface?.Notify(
                        $"Replace was not applied while stopped: editing '{group.Key.Module}' would reset the debugger. "
                            + "Reset the run and replace again."
                    );
                    return 0;
                }

                planned.Add((group.Key.ProjectId, resolvedOwner, group.Key.Module, beforeSource, adopted, inModule));
            }

            catch (Exception ex)
            {
                Log.Info($"search: could not prepare replacement in {group.Key.Module} ({ex.GetType().Name})");
            }
        }

        var replaced = 0;

        foreach (var (projectId, resolvedOwner, moduleName, _, adopted, inModule) in planned)
        {
            try
            {
                if (
                    WriteModule(
                        moduleName,
                        adopted,
                        resolvedOwner ?? projectId,
                        hostRewrite: true,
                        clearUnwritten: true,
                        deferBatchRefresh: true
                    ) is { } refused
                )
                {
                    Log.Warn($"search: replace in {moduleName} refused ({refused})");
                    _editorSurface?.Notify(refused);
                    continue;
                }

                replaced += inModule;
            }

            catch (Exception ex)
            {
                Log.Info($"search: could not replace in {moduleName} ({ex.GetType().Name})");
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
