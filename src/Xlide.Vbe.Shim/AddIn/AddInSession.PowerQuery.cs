using System.Globalization;
using System.Text.Json;
using Xlide.Vbe.Core.PowerQuery;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.PowerQuery;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * POWER QUERY (Excel): workbook queries, connections, load targets, and DataMashup groups.
 *
 * ONE BRAIN, TWO DOORS. Both the UI bridge (`powerQuery` messages) and the HTTP api (`powerquery`
 * route) execute through HandlePowerQueryOnHost. All COM objects (Workbook, Queries, WorkbookQuery,
 * Connections, OLEDBConnection, Model, CustomXMLParts) are owned and deterministically disposed on
 * the host STA thread via `using var`. Never writes to DataMashup CustomXMLParts directly; all
 * live mutations go through Excel's Workbook.Queries and Workbook.Connections COM interfaces.
 *
 * Refresh operations can block Excel's STA thread or raise native Excel dialogs (credentials,
 * privacy levels, formula firewall). From the WebView2 UI, refresh/refreshAll are ALWAYS deferred
 * via RunOnHostThread so they never execute inside a WebMessageReceived callback.
 */
internal sealed partial class AddInSession
{
    private const string PowerQueryFace = "pq";

    /// <summary>Open Power Query code tabs on the strip, keyed by ProjectId + QueryName.</summary>
    private readonly List<PowerQueryTab> _pqTabs = [];

    /// <summary>The Power Query tab holding the active slot, when one is.</summary>
    private PowerQueryTab? _activePqTab;

    /// <summary>Monotonic stamp bumped on Power Query mutations for lightweight UI invalidation.</summary>
    private int _pqStamp;

    private readonly record struct PowerQueryTab(string QueryName, string ProjectId);

    private static bool IsPowerQueryFace(string? face) =>
        string.Equals(face, PowerQueryFace, StringComparison.Ordinal);

    private static bool SamePowerQueryTab(PowerQueryTab tab, string queryName, string projectId) =>
        string.Equals(tab.QueryName, queryName, StringComparison.OrdinalIgnoreCase)
        && string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase);

    private void OpenOrActivatePowerQueryTab(string queryName, string projectId)
    {
        var index = _pqTabs.FindIndex(tab => SamePowerQueryTab(tab, queryName, projectId));
        if (index < 0)
        {
            _pqTabs.Add(new PowerQueryTab(queryName, projectId));
            index = _pqTabs.Count - 1;
        }

        _activeDesignerTab = null;
        _activeHistoryTab = null;
        _activePqTab = _pqTabs[index];
        PublishModules();
        _editorSurface?.Focus();
    }

    private void ActivatePowerQueryTab(string queryName, string? projectDisplay)
    {
        var projectId = ResolveProjectIdForPowerQuery(projectDisplay) ?? _shownProject ?? string.Empty;
        if (string.IsNullOrEmpty(projectId))
        {
            return;
        }

        OpenOrActivatePowerQueryTab(queryName, projectId);
    }

    private void ClosePowerQueryTab(string queryName, string? projectDisplay)
    {
        var projectId = ResolveProjectIdForPowerQuery(projectDisplay);
        var removed = _pqTabs.RemoveAll(tab =>
            string.Equals(tab.QueryName, queryName, StringComparison.OrdinalIgnoreCase)
            && (projectId is null || string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)));

        if (_activePqTab is { } shown
            && string.Equals(shown.QueryName, queryName, StringComparison.OrdinalIgnoreCase)
            && (projectId is null || string.Equals(shown.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)))
        {
            _activePqTab = null;
        }

        if (removed > 0)
        {
            PublishModules();
        }
    }

    private void RenamePowerQueryTab(string oldName, string newName, string projectId)
    {
        var changed = false;
        for (var i = 0; i < _pqTabs.Count; i++)
        {
            if (SamePowerQueryTab(_pqTabs[i], oldName, projectId))
            {
                _pqTabs[i] = _pqTabs[i] with { QueryName = newName };
                changed = true;
            }
        }

        if (_activePqTab is { } shown && SamePowerQueryTab(shown, oldName, projectId))
        {
            _activePqTab = shown with { QueryName = newName };
            changed = true;
        }

        if (changed)
        {
            PublishModules();
        }
    }

    private string? ResolveProjectIdForPowerQuery(string? asked)
    {
        if (string.IsNullOrWhiteSpace(asked))
        {
            return _shownProject ?? _projectNames.Keys.FirstOrDefault();
        }

        if (_projectNames.ContainsKey(asked))
        {
            return asked;
        }

        foreach (var (id, name) in _projectNames)
        {
            if (string.Equals(name, asked, StringComparison.OrdinalIgnoreCase)
                || string.Equals(DisplayFromProjectId(id), asked, StringComparison.OrdinalIgnoreCase))
            {
                return id;
            }
        }

        return null;
    }

    private void BumpPowerQueryStamp()
    {
        var stamp = Interlocked.Increment(ref _pqStamp);
        _editorSurface?.SendPowerQueryStamp(stamp);
    }

    private void OnPowerQueryRequested(int requestId, IReadOnlyDictionary<string, string> args, string body)
    {
        var surface = _editorSurface;
        if (surface is null)
        {
            return;
        }

        args.TryGetValue("action", out var actionRaw);
        var action = string.IsNullOrWhiteSpace(actionRaw) ? "list" : actionRaw.Trim();

        // Refresh / RefreshAll can raise native Excel modal dialogs (credentials, privacy levels,
        // formula firewall). Never run them inline inside WebMessageReceived, which would deadlock
        // the WebView2 message pump.
        if (string.Equals(action, "refresh", StringComparison.OrdinalIgnoreCase)
            || string.Equals(action, "refreshAll", StringComparison.OrdinalIgnoreCase))
        {
            var argsCopy = new Dictionary<string, string>(args, StringComparer.OrdinalIgnoreCase);
            surface.RunOnHostThread(() =>
            {
                var json = HandlePowerQueryOnHost(argsCopy, body);
                _editorSurface?.SendPowerQueryResult(requestId, json);
            });
            return;
        }

        var immediateJson = HandlePowerQueryOnHost(args, body);
        surface.SendPowerQueryResult(requestId, immediateJson);
    }

    private string HandlePowerQueryApiPool(ApiServer.ApiRequest request)
    {
        var args = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (key, value) in request.Query)
        {
            args[key] = value;
        }

        args.TryGetValue("action", out var actionRaw);
        var action = string.IsNullOrWhiteSpace(actionRaw) ? "list" : actionRaw.Trim();
        var body = request.Body ?? string.Empty;

        // Longer budget for refresh/refreshAll, normal host lane for read/write.
        var isRefresh = string.Equals(action, "refresh", StringComparison.OrdinalIgnoreCase)
            || string.Equals(action, "refreshAll", StringComparison.OrdinalIgnoreCase);

        return CrossToHostWithBudget(
            "powerquery",
            isRefresh ? TimeSpan.FromSeconds(30) : TimeSpan.FromSeconds(5),
            () => HandlePowerQueryOnHost(args, body));
    }

    private string CrossToHostWithBudget(string routeName, TimeSpan budget, Func<string> work)
    {
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            return work();
        }

        var surface = _editorSurface;
        if (surface is null)
        {
            return JsonSerializer.Serialize(
                new PowerQueryMutationReply(false, routeName, null, null, null, 0, null, "Editor surface is not running.", null),
                PowerQueryJsonContext.Default.PowerQueryMutationReply);
        }

        var done = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        surface.RunOnHostThread(() =>
        {
            try
            {
                done.TrySetResult(work());
            }
            catch (Exception ex)
            {
                done.TrySetResult(JsonSerializer.Serialize(
                    new PowerQueryMutationReply(false, routeName, null, null, null, 0, null, ex.Message, null),
                    PowerQueryJsonContext.Default.PowerQueryMutationReply));
            }
        });

        if (!done.Task.Wait(budget))
        {
            return JsonSerializer.Serialize(
                new PowerQueryMutationReply(
                    false,
                    routeName,
                    null,
                    null,
                    null,
                    0,
                    null,
                    $"Power Query '{routeName}' did not finish within {(int)budget.TotalSeconds}s (Excel may be waiting on a dialog or slow data source).",
                    null),
                PowerQueryJsonContext.Default.PowerQueryMutationReply);
        }

        return done.Task.Result;
    }

    private string HandlePowerQueryOnHost(IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("action", out var actionRaw);
        var action = string.IsNullOrWhiteSpace(actionRaw) ? "list" : actionRaw.Trim();
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);

        var host = HostApp.Name;
        if (!string.Equals(host, "excel", StringComparison.OrdinalIgnoreCase))
        {
            if (string.Equals(action, "list", StringComparison.OrdinalIgnoreCase))
            {
                return JsonSerializer.Serialize(
                    new PowerQueryListReply(
                        true,
                        false,
                        host,
                        Volatile.Read(ref _pqStamp),
                        [],
                        $"Power Query is only available in Excel (current host: {host})."),
                    PowerQueryJsonContext.Default.PowerQueryListReply);
            }

            return JsonSerializer.Serialize(
                new PowerQueryMutationReply(
                    false,
                    action,
                    projectArg,
                    nameArg,
                    null,
                    0,
                    null,
                    $"Power Query is only available in Excel (current host: {host}).",
                    null),
                PowerQueryJsonContext.Default.PowerQueryMutationReply);
        }

        return action.ToLowerInvariant() switch
        {
            "list" => JsonSerializer.Serialize(
                GatherPowerQuerySnapshot(projectArg),
                PowerQueryJsonContext.Default.PowerQueryListReply),
            "open" => HandlePowerQueryOpen(projectArg, nameArg),
            "close" => HandlePowerQueryClose(projectArg, nameArg),
            "create" => HandlePowerQueryCreate(projectArg, body),
            "update" => HandlePowerQueryUpdate(projectArg, nameArg, body),
            "delete" => HandlePowerQueryDelete(projectArg, nameArg, args, body),
            "refresh" => HandlePowerQueryRefresh(projectArg, nameArg),
            "refreshall" => HandlePowerQueryRefreshAll(projectArg),
            _ => JsonSerializer.Serialize(
                new PowerQueryMutationReply(
                    false,
                    action,
                    projectArg,
                    nameArg,
                    null,
                    0,
                    null,
                    $"Unknown Power Query action '{action}'.",
                    null),
                PowerQueryJsonContext.Default.PowerQueryMutationReply),
        };
    }

    private string HandlePowerQueryOpen(string? projectArg, string? nameArg)
    {
        if (string.IsNullOrWhiteSpace(nameArg))
        {
            return SerializeMutation(false, "open", projectArg, nameArg, null, 0, null, "Query name is required.", null);
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "open", projectArg, nameArg, null, 0, null, "Workbook project was not found.", null);
        }

        OpenOrActivatePowerQueryTab(nameArg.Trim(), projectId);
        return SerializeMutation(true, "open", DisplayFromProjectId(projectId), nameArg.Trim(), null, 0, "Opened Power Query code tab.", null, null);
    }

    private string HandlePowerQueryClose(string? projectArg, string? nameArg)
    {
        if (string.IsNullOrWhiteSpace(nameArg))
        {
            return SerializeMutation(false, "close", projectArg, nameArg, null, 0, null, "Query name is required.", null);
        }

        ClosePowerQueryTab(nameArg.Trim(), projectArg);
        return SerializeMutation(true, "close", projectArg, nameArg.Trim(), null, 0, "Closed Power Query code tab.", null, null);
    }

    private string HandlePowerQueryCreate(string? projectArg, string body)
    {
        var payload = ParseWriteBody(body);
        var queryName = payload?.Name?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "create", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var formula = payload?.Formula;
        if (string.IsNullOrWhiteSpace(formula))
        {
            formula = "let\r\n    Source = \"\"\r\nin\r\n    Source";
        }

        var description = payload?.Description ?? string.Empty;
        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "create", projectArg, queryName, null, 0, null, "Workbook project was not found.", null);
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializeMutation(false, "create", display, queryName, null, 0, null, $"Workbook '{display}' could not be reached in Excel.", null);
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(false, "create", display, queryName, null, 0, null, "This version of Excel does not expose Workbook.Queries.", null);
        }

        try
        {
            using var queries = book.GetObject("Queries");
            if (queries is null)
            {
                return SerializeMutation(false, "create", display, queryName, null, 0, null, "Workbook.Queries returned null.", null);
            }

            DispatchObject? created = null;
            try
            {
                if (!string.IsNullOrEmpty(description))
                {
                    try
                    {
                        created = queries.CallObject("Add", queryName, formula, description);
                    }
                    catch
                    {
                        created = queries.CallObject("Add", queryName, formula);
                        created?.SetString("Description", description);
                    }
                }
                else
                {
                    created = queries.CallObject("Add", queryName, formula);
                }
            }
            finally
            {
                created?.Dispose();
            }

            BumpPowerQueryStamp();
            PublishModules();
            var state = GatherPowerQuerySnapshot(null);
            return SerializeMutation(true, "create", display, queryName, null, 0, $"Created query '{queryName}'.", null, state);
        }
        catch (Exception ex)
        {
            Log.Error($"powerquery create '{queryName}' failed: {ex.Message}");
            return SerializeMutation(false, "create", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private string HandlePowerQueryUpdate(string? projectArg, string? nameArg, string body)
    {
        var payload = ParseWriteBody(body);
        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload?.Name)?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "update", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "update", projectArg, queryName, null, 0, null, "Workbook project was not found.", null);
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializeMutation(false, "update", display, queryName, null, 0, null, $"Workbook '{display}' could not be reached in Excel.", null);
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(false, "update", display, queryName, null, 0, null, "This version of Excel does not expose Workbook.Queries.", null);
        }

        try
        {
            using var queries = book.GetObject("Queries");
            if (queries is null)
            {
                return SerializeMutation(false, "update", display, queryName, null, 0, null, "Workbook.Queries returned null.", null);
            }

            using var query = FindQueryByName(queries, queryName);
            if (query is null)
            {
                return SerializeMutation(false, "update", display, queryName, null, 0, null, $"Query '{queryName}' was not found in '{display}'.", null);
            }

            if (payload?.Formula is not null)
            {
                query.SetString("Formula", payload.Formula);
            }

            if (payload?.Description is not null)
            {
                query.SetString("Description", payload.Description);
            }

            var finalName = queryName;
            var renamed = false;
            if (!string.IsNullOrWhiteSpace(payload?.NewName)
                && !string.Equals(payload.NewName.Trim(), queryName, StringComparison.Ordinal))
            {
                var candidate = payload.NewName.Trim();
                query.SetString("Name", candidate);
                finalName = candidate;
                renamed = true;
            }

            var updatedRefs = 0;
            if (payload?.RelatedUpdates is { Length: > 0 } related)
            {
                foreach (var upd in related)
                {
                    if (string.IsNullOrWhiteSpace(upd.Name))
                    {
                        continue;
                    }

                    using var dep = FindQueryByName(queries, upd.Name);
                    if (dep is not null)
                    {
                        dep.SetString("Formula", upd.Formula);
                        updatedRefs++;
                    }
                }
            }

            if (renamed)
            {
                RenamePowerQueryTab(queryName, finalName, projectId);
            }

            BumpPowerQueryStamp();
            PublishModules();
            var state = GatherPowerQuerySnapshot(null);
            return SerializeMutation(
                true,
                "update",
                display,
                queryName,
                renamed ? finalName : null,
                updatedRefs,
                renamed ? $"Renamed '{queryName}' to '{finalName}'." : $"Updated '{queryName}'.",
                null,
                state);
        }
        catch (Exception ex)
        {
            Log.Error($"powerquery update '{queryName}' failed: {ex.Message}");
            return SerializeMutation(false, "update", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private string HandlePowerQueryDelete(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body)
    {
        var payload = ParseWriteBody(body);
        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload?.Name)?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "delete", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var deleteConnection = payload?.DeleteConnection
            ?? (args.TryGetValue("deleteConnection", out var dc) && (dc == "1" || string.Equals(dc, "true", StringComparison.OrdinalIgnoreCase)));

        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "delete", projectArg, queryName, null, 0, null, "Workbook project was not found.", null);
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializeMutation(false, "delete", display, queryName, null, 0, null, $"Workbook '{display}' could not be reached in Excel.", null);
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(false, "delete", display, queryName, null, 0, null, "This version of Excel does not expose Workbook.Queries.", null);
        }

        try
        {
            using var queries = book.GetObject("Queries");
            if (queries is null)
            {
                return SerializeMutation(false, "delete", display, queryName, null, 0, null, "Workbook.Queries returned null.", null);
            }

            using var query = FindQueryByName(queries, queryName);
            if (query is null)
            {
                return SerializeMutation(false, "delete", display, queryName, null, 0, null, $"Query '{queryName}' was not found in '{display}'.", null);
            }

            if (deleteConnection)
            {
                try
                {
                    query.Invoke("Delete", true);
                }
                catch
                {
                    // Older Excel 2016 builds take no argument on WorkbookQuery.Delete().
                    query.Invoke("Delete");
                    TryDeleteMatchingConnection(book, queryName);
                }
            }
            else
            {
                query.Invoke("Delete");
            }

            ClosePowerQueryTab(queryName, projectId);
            BumpPowerQueryStamp();
            PublishModules();
            var state = GatherPowerQuerySnapshot(null);
            return SerializeMutation(true, "delete", display, queryName, null, 0, $"Deleted query '{queryName}'.", null, state);
        }
        catch (Exception ex)
        {
            Log.Error($"powerquery delete '{queryName}' failed: {ex.Message}");
            return SerializeMutation(false, "delete", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private string HandlePowerQueryRefresh(string? projectArg, string? nameArg)
    {
        var queryName = nameArg?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "refresh", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "refresh", projectArg, queryName, null, 0, null, "Workbook project was not found.", null);
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializeMutation(false, "refresh", display, queryName, null, 0, null, $"Workbook '{display}' could not be reached in Excel.", null);
        }

        try
        {
            // Prefer matching WorkbookConnection so we can inspect/report connection-only status cleanly.
            using var conn = FindMatchingConnection(book, queryName);
            if (conn is not null)
            {
                conn.Invoke("Refresh");
                BumpPowerQueryStamp();
                var state = GatherPowerQuerySnapshot(null);
                return SerializeMutation(true, "refresh", display, queryName, null, 0, $"Refreshed '{queryName}'.", null, state);
            }

            // Fallback to WorkbookQuery.Refresh() on newer Office 365 builds when no connection exists.
            if (book.GetDispId("Queries") != DispId.Unknown)
            {
                using var queries = book.GetObject("Queries");
                using var query = queries is not null ? FindQueryByName(queries, queryName) : null;
                if (query is null)
                {
                    return SerializeMutation(false, "refresh", display, queryName, null, 0, null, $"Query '{queryName}' was not found in '{display}'.", null);
                }

                if (query.GetDispId("Refresh") != DispId.Unknown)
                {
                    query.Invoke("Refresh");
                    BumpPowerQueryStamp();
                    var state = GatherPowerQuerySnapshot(null);
                    return SerializeMutation(true, "refresh", display, queryName, null, 0, $"Refreshed '{queryName}'.", null, state);
                }
            }

            return SerializeMutation(
                false,
                "refresh",
                display,
                queryName,
                null,
                0,
                null,
                $"'{queryName}' is connection-only with no refreshable workbook connection.",
                null);
        }
        catch (Exception ex)
        {
            Log.Error($"powerquery refresh '{queryName}' failed: {ex.Message}");
            return SerializeMutation(false, "refresh", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private string HandlePowerQueryRefreshAll(string? projectArg)
    {
        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "refreshAll", projectArg, null, null, 0, null, "Workbook project was not found.", null);
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializeMutation(false, "refreshAll", display, null, null, 0, null, $"Workbook '{display}' could not be reached in Excel.", null);
        }

        try
        {
            book.Invoke("RefreshAll");
            BumpPowerQueryStamp();
            var state = GatherPowerQuerySnapshot(null);
            return SerializeMutation(true, "refreshAll", display, null, null, 0, $"Triggered RefreshAll on '{display}'.", null, state);
        }
        catch (Exception ex)
        {
            Log.Error($"powerquery refreshAll on '{display}' failed: {ex.Message}");
            return SerializeMutation(false, "refreshAll", display, null, null, 0, null, ex.Message, null);
        }
    }

    private PowerQueryListReply GatherPowerQuerySnapshot(string? projectFilter)
    {
        var results = new List<PowerQueryWorkbookReply>();
        var targetProjectId = string.IsNullOrWhiteSpace(projectFilter)
            ? null
            : ResolveProjectIdForPowerQuery(projectFilter);

        var projectIds = targetProjectId is not null
            ? [targetProjectId]
            : _projectNames.Keys.ToList();

        var anySupported = false;

        foreach (var projectId in projectIds)
        {
            var display = DisplayFromProjectId(projectId);
            if (string.IsNullOrWhiteSpace(display) || IsProjectIgnored(projectId, display))
            {
                continue;
            }

            using var book = FindWorkbookWithRetry(display);
            if (book is null)
            {
                // Add-ins (.xlam) or hidden workbooks may not appear in Workbooks; skip silently unless explicitly targeted.
                if (targetProjectId is not null)
                {
                    results.Add(new PowerQueryWorkbookReply(
                        projectId,
                        display,
                        false,
                        false,
                        [],
                        [],
                        $"Workbook '{display}' could not be reached in Excel."));
                }

                continue;
            }

            if (book.GetDispId("Queries") == DispId.Unknown)
            {
                results.Add(new PowerQueryWorkbookReply(
                    projectId,
                    display,
                    false,
                    false,
                    [],
                    [],
                    "This version of Excel does not expose Workbook.Queries."));
                continue;
            }

            anySupported = true;
            results.Add(ReadWorkbookPowerQueries(book, projectId, display));
        }

        return new PowerQueryListReply(
            true,
            anySupported || results.Count == 0,
            HostApp.Name,
            Volatile.Read(ref _pqStamp),
            [.. results],
            null);
    }

    private static PowerQueryWorkbookReply ReadWorkbookPowerQueries(
        DispatchObject book,
        string projectId,
        string display)
    {
        try
        {
            var mashup = ReadDataMashupMetadata(book);
            var connectionMap = ReadPowerQueryConnections(book);
            var modelCounts = ReadModelTableCounts(book);

            var fastCombine = false;
            var items = new List<PowerQueryItemReply>();

            using (var queries = book.GetObject("Queries"))
            {
                if (queries is not null)
                {
                    _ = queries.TryGetBool("FastCombine", out fastCombine);
                    var count = queries.GetInt32("Count");
                    for (var i = 1; i <= count; i++)
                    {
                        using var query = queries.GetItem(i);
                        if (query is null)
                        {
                            continue;
                        }

                        var name = query.GetString("Name") ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(name))
                        {
                            continue;
                        }

                        var formula = query.GetString("Formula") ?? string.Empty;
                        var description = query.GetString("Description") ?? string.Empty;

                        mashup.Entries.TryGetValue(name, out var entry);
                        connectionMap.TryGetValue(name, out var connInfo);

                        int? recordCount = null;
                        if (connInfo?.InModel == true && modelCounts.TryGetValue(name, out var rc))
                        {
                            recordCount = rc;
                        }

                        var connReply = connInfo is not null
                            ? connInfo with { RecordCount = recordCount }
                            : new PowerQueryConnectionReply(null, "connectionOnly", [], false, null, null, false, true);

                        items.Add(new PowerQueryItemReply(
                            name,
                            formula,
                            description,
                            entry?.GroupId,
                            entry?.Order,
                            entry?.IsParameterQuery ?? false,
                            entry?.ResultType,
                            connReply));
                    }
                }
            }

            // Sort by DataMashup UI order when present, then alphabetically.
            items.Sort(static (a, b) =>
            {
                var ordA = a.Order ?? int.MaxValue;
                var ordB = b.Order ?? int.MaxValue;
                var cmp = ordA.CompareTo(ordB);
                return cmp != 0 ? cmp : StringComparer.OrdinalIgnoreCase.Compare(a.Name, b.Name);
            });

            var groups = mashup.Groups
                .Select(static g => new PowerQueryGroupReply(g.Id, g.Name, g.Description, g.ParentId, g.Order))
                .ToArray();

            return new PowerQueryWorkbookReply(
                projectId,
                display,
                true,
                fastCombine,
                groups,
                [.. items],
                null);
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery read '{display}': {ex.Message}");
            return new PowerQueryWorkbookReply(projectId, display, false, false, [], [], ex.Message);
        }
    }

    private static DataMashupMetadata.MashupSnapshot ReadDataMashupMetadata(DispatchObject book)
    {
        try
        {
            if (book.GetDispId("CustomXMLParts") == DispId.Unknown)
            {
                return DataMashupMetadata.MashupSnapshot.Empty;
            }

            using var parts = book.GetObject("CustomXMLParts");
            if (parts is null)
            {
                return DataMashupMetadata.MashupSnapshot.Empty;
            }

            using var mashupParts = parts.CallObject("SelectByNamespace", DataMashupMetadata.MashupNamespace);
            if (mashupParts is null)
            {
                return DataMashupMetadata.MashupSnapshot.Empty;
            }

            var count = mashupParts.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                using var part = mashupParts.GetItem(i);
                var xml = part?.GetString("XML");
                if (!string.IsNullOrWhiteSpace(xml))
                {
                    var snapshot = DataMashupMetadata.ParseCustomXml(xml);
                    if (snapshot.Groups.Count > 0 || snapshot.Entries.Count > 0)
                    {
                        return snapshot;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery mashup metadata read skipped: {ex.Message}");
        }

        return DataMashupMetadata.MashupSnapshot.Empty;
    }

    private static Dictionary<string, PowerQueryConnectionReply> ReadPowerQueryConnections(DispatchObject book)
    {
        var map = new Dictionary<string, PowerQueryConnectionReply>(StringComparer.OrdinalIgnoreCase);
        try
        {
            if (book.GetDispId("Connections") == DispId.Unknown)
            {
                return map;
            }

            using var connections = book.GetObject("Connections");
            if (connections is null)
            {
                return map;
            }

            var count = connections.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                using var conn = connections.GetItem(i);
                if (conn is null)
                {
                    continue;
                }

                var connName = conn.GetString("Name") ?? string.Empty;
                var queryName = TryExtractQueryNameFromConnection(conn, connName, out var refreshDate, out var backgroundQuery);
                if (string.IsNullOrWhiteSpace(queryName))
                {
                    continue;
                }

                _ = conn.TryGetBool("InModel", out var inModel);
                _ = conn.TryGetBool("RefreshWithRefreshAll", out var refreshAll);
                var ranges = ReadConnectionRanges(conn);

                var loadTarget = (ranges.Length > 0, inModel) switch
                {
                    (true, true) => "worksheetAndModel",
                    (true, false) => "worksheet",
                    (false, true) => "dataModel",
                    _ => "connectionOnly",
                };

                map[queryName] = new PowerQueryConnectionReply(
                    connName,
                    loadTarget,
                    ranges,
                    inModel,
                    null,
                    refreshDate,
                    refreshAll,
                    backgroundQuery);
            }
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery connections read skipped: {ex.Message}");
        }

        return map;
    }

    private static string? TryExtractQueryNameFromConnection(
        DispatchObject conn,
        string connName,
        out string? refreshDate,
        out bool backgroundQuery)
    {
        refreshDate = null;
        backgroundQuery = true;

        try
        {
            var connType = conn.TryGetInt32("Type", out var t) ? t : 0;
            // xlConnectionTypeOLEDB == 1
            if (connType == 1 && conn.GetDispId("OLEDBConnection") != DispId.Unknown)
            {
                using var oledb = conn.GetObject("OLEDBConnection");
                if (oledb is not null)
                {
                    _ = oledb.TryGetBool("BackgroundQuery", out backgroundQuery);
                    if (oledb.TryGetDateTime("RefreshDate", out var dt))
                    {
                        refreshDate = dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                    }

                    var connString = oledb.GetString("Connection") ?? string.Empty;
                    if (connString.Contains("Microsoft.Mashup.OleDb", StringComparison.OrdinalIgnoreCase))
                    {
                        var location = ExtractConnectionStringProperty(connString, "Location");
                        if (!string.IsNullOrWhiteSpace(location))
                        {
                            return location;
                        }
                    }
                }
            }
        }
        catch
        {
            // Fall through to default naming convention.
        }

        const string prefix = "Query - ";
        if (connName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) && connName.Length > prefix.Length)
        {
            return connName[prefix.Length..].Trim();
        }

        return null;
    }

    private static string? ExtractConnectionStringProperty(string connString, string key)
    {
        foreach (var part in connString.Split(';'))
        {
            var eq = part.IndexOf('=');
            if (eq <= 0)
            {
                continue;
            }

            var k = part[..eq].Trim();
            if (string.Equals(k, key, StringComparison.OrdinalIgnoreCase))
            {
                return part[(eq + 1)..].Trim().Trim('"');
            }
        }

        return null;
    }

    private static string[] ReadConnectionRanges(DispatchObject conn)
    {
        var list = new List<string>();
        try
        {
            if (conn.GetDispId("Ranges") == DispId.Unknown)
            {
                return [];
            }

            using var ranges = conn.GetObject("Ranges");
            if (ranges is null)
            {
                return [];
            }

            var count = ranges.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                using var range = ranges.GetItem(i);
                if (range is null)
                {
                    continue;
                }

                var addr = range.GetString("Address") ?? string.Empty;
                string? sheetName = null;
                try
                {
                    using var ws = range.GetObject("Worksheet");
                    sheetName = ws?.GetString("Name");
                }
                catch
                {
                    // Address alone is still useful.
                }

                if (!string.IsNullOrWhiteSpace(addr))
                {
                    list.Add(string.IsNullOrWhiteSpace(sheetName) ? addr : $"{sheetName}!{addr}");
                }
            }
        }
        catch
        {
            // Ignore unreadable range entries.
        }

        return [.. list];
    }

    private static Dictionary<string, int> ReadModelTableCounts(DispatchObject book)
    {
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        try
        {
            if (book.GetDispId("Model") == DispId.Unknown)
            {
                return counts;
            }

            using var model = book.GetObject("Model");
            if (model is null || model.GetDispId("ModelTables") == DispId.Unknown)
            {
                return counts;
            }

            using var tables = model.GetObject("ModelTables");
            if (tables is null)
            {
                return counts;
            }

            var count = tables.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                using var table = tables.GetItem(i);
                if (table is null)
                {
                    continue;
                }

                var name = table.GetString("Name");
                if (!string.IsNullOrWhiteSpace(name) && table.TryGetInt32("RecordCount", out var rc))
                {
                    counts[name] = rc;
                }
            }
        }
        catch
        {
            // Data Model may not be initialized in the workbook.
        }

        return counts;
    }

    private static DispatchObject? FindQueryByName(DispatchObject queries, string name)
    {
        var count = queries.GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            var item = queries.GetItem(i);
            if (item is null)
            {
                continue;
            }

            var transferred = false;
            try
            {
                var itemName = item.GetString("Name");
                if (string.Equals(itemName, name, StringComparison.OrdinalIgnoreCase))
                {
                    transferred = true;
                    return item;
                }
            }
            finally
            {
                if (!transferred)
                {
                    item.Dispose();
                }
            }
        }

        return null;
    }

    private static DispatchObject? FindMatchingConnection(DispatchObject book, string queryName)
    {
        if (book.GetDispId("Connections") == DispId.Unknown)
        {
            return null;
        }

        using var connections = book.GetObject("Connections");
        if (connections is null)
        {
            return null;
        }

        var count = connections.GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            var conn = connections.GetItem(i);
            if (conn is null)
            {
                continue;
            }

            var transferred = false;
            try
            {
                var connName = conn.GetString("Name") ?? string.Empty;
                var matched = TryExtractQueryNameFromConnection(conn, connName, out _, out _);
                if (string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase))
                {
                    transferred = true;
                    return conn;
                }
            }
            finally
            {
                if (!transferred)
                {
                    conn.Dispose();
                }
            }
        }

        return null;
    }

    private static void TryDeleteMatchingConnection(DispatchObject book, string queryName)
    {
        try
        {
            using var conn = FindMatchingConnection(book, queryName);
            conn?.Invoke("Delete");
        }
        catch
        {
            // Connection may already be gone.
        }
    }

    private DispatchObject? FindWorkbookWithRetry(string display)
    {
        try
        {
            return FindWorkbookByDisplay(display);
        }
        catch
        {
            _hostApp?.Dispose();
            _hostApp = null;
            try
            {
                return FindWorkbookByDisplay(display);
            }
            catch
            {
                return null;
            }
        }
    }

    private static PowerQueryWriteBody? ParseWriteBody(string body)
    {
        if (string.IsNullOrWhiteSpace(body))
        {
            return null;
        }

        try
        {
            return JsonSerializer.Deserialize(body, PowerQueryJsonContext.Default.PowerQueryWriteBody);
        }
        catch
        {
            return null;
        }
    }

    private static string SerializeMutation(
        bool ok,
        string action,
        string? project,
        string? queryName,
        string? newName,
        int updatedReferences,
        string? detail,
        string? refusal,
        PowerQueryListReply? state) =>
        JsonSerializer.Serialize(
            new PowerQueryMutationReply(ok, action, project, queryName, newName, updatedReferences, detail, refusal, state),
            PowerQueryJsonContext.Default.PowerQueryMutationReply);
}
