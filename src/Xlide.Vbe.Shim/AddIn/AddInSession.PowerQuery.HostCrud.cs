using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using Xlide.Vbe.Core.PowerQuery;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.PowerQuery;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * POWER QUERY (Excel): workbook queries, connections, load targets, DataMashup groups, and
 * live data previews (see AddInSession.PowerQuery.Preview.cs).
 *
 * ONE BRAIN, TWO DOORS. Both the UI bridge (`powerQuery` messages) and the HTTP api (`powerquery`
 * route) execute through HandlePowerQueryOnHost. All COM objects (Workbook, Queries, WorkbookQuery,
 * Connections, OLEDBConnection, Model, CustomXMLParts) are owned and deterministically disposed on
 * the host STA thread via `using var`. Never writes to DataMashup CustomXMLParts directly; all
 * live mutations go through Excel's Workbook.Queries and Workbook.Connections COM interfaces.
 *
 * Refresh, Load, and Live Preview operations can block Excel's STA thread or raise native Excel
 * dialogs (credentials, privacy levels, formula firewall). From the WebView2 UI, these actions are
 * ALWAYS deferred via RunOnHostThread so they never execute inside a WebMessageReceived callback.
 */
internal sealed partial class AddInSession
{
    private string NonExcelPowerQueryReply(IReadOnlyDictionary<string, string> args)
    {
        args.TryGetValue("action", out var actionRaw);
        var action = string.IsNullOrWhiteSpace(actionRaw) ? "list" : actionRaw.Trim();
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var host = HostApp.Name;

        if (string.Equals(action, "list", StringComparison.OrdinalIgnoreCase))
        {
            return JsonSerializer.Serialize(
                new PowerQueryListReply(
                    true,
                    false,
                    host,
                    Volatile.Read(ref _pqStamp),
                    [],
                    $"Power Query is only available in Excel (current host: {host})."
                ),
                PowerQueryJsonContext.Default.PowerQueryListReply
            );
        }

        return SerializeMutation(
            false,
            action,
            projectArg,
            nameArg,
            null,
            0,
            null,
            $"Power Query is only available in Excel (current host: {host}).",
            null
        );
    }

    private string HandlePowerQueryOnHost(IReadOnlyDictionary<string, string> args, string body) =>
        HandlePowerQueryOnHost(args, body, fromPage: false, out _);

    private string HandlePowerQueryOnHost(
        IReadOnlyDictionary<string, string> args,
        string body,
        bool fromPage,
        out bool needsPublish
    )
    {
        var prevFromPage = _pqOriginatingFromPage;
        var prevPendingPublish = _pqPendingPublishModules;
        _pqOriginatingFromPage = fromPage;
        _pqPendingPublishModules = false;
        needsPublish = false;

        try
        {
            if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
            {
                return NonExcelPowerQueryReply(args);
            }

            args.TryGetValue("action", out var actionRaw);
            var action = string.IsNullOrWhiteSpace(actionRaw) ? "list" : actionRaw.Trim();
            args.TryGetValue("project", out var projectArg);
            args.TryGetValue("name", out var nameArg);

            var lowerAction = action.ToLowerInvariant();

            if (
                (_pqLivePreviewInFlight || _pqBlockingOpInFlight)
                && lowerAction is "create"
                    or "update"
                    or "delete"
                    or "load"
                    or "refresh"
                    or "refreshall"
                    or "fastcombine"
            )
            {
                return SerializeMutation(
                    false,
                    action,
                    projectArg,
                    nameArg,
                    null,
                    0,
                    null,
                    "Another Power Query refresh, load, or live preview is currently in progress; wait for it to finish and try again.",
                    null
                );
            }

            var result = lowerAction switch
            {
                "list" => JsonSerializer.Serialize(
                    GatherPowerQuerySnapshot(projectArg),
                    PowerQueryJsonContext.Default.PowerQueryListReply
                ),
                "get" => HandlePowerQueryGetPool(args, onHostThread: true),
                "open" => HandlePowerQueryOpen(projectArg, nameArg),
                "close" => HandlePowerQueryClose(projectArg, nameArg),
                "create" => HandlePowerQueryCreate(projectArg, args, body),
                "update" => HandlePowerQueryUpdate(projectArg, nameArg, args, body),
                "delete" => HandlePowerQueryDelete(projectArg, nameArg, args, body),
                "load" => HandlePowerQueryLoad(projectArg, nameArg, args, body),
                "refresh" => HandlePowerQueryRefresh(projectArg, nameArg),
                "refreshall" => HandlePowerQueryRefreshAll(projectArg),
                "preview" => HandlePowerQueryPreview(projectArg, nameArg, args, body),
                "fastcombine" => HandlePowerQueryFastCombine(projectArg, args, body),
                _ => SerializeMutation(
                    false,
                    action,
                    projectArg,
                    nameArg,
                    null,
                    0,
                    null,
                    $"Unknown Power Query action '{action}'.",
                    null
                )
            };
            needsPublish = _pqPendingPublishModules;
            return result;
        }

        finally
        {
            _pqOriginatingFromPage = prevFromPage;
            _pqPendingPublishModules = prevPendingPublish;
        }
    }

    private string HandlePowerQueryOpen(string? projectArg, string? nameArg)
    {
        var trimmedName = nameArg?.Trim() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(trimmedName))
        {
            return SerializeMutation(
                false,
                "open",
                projectArg,
                nameArg,
                null,
                0,
                null,
                "Query name is required.",
                null
            );
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "open",
                projectArg,
                trimmedName,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        var canonicalName = trimmedName;

        using (var book = FindWorkbookWithRetry(display))
        {
            if (book is null)
            {
                return SerializeMutation(
                    false,
                    "open",
                    display,
                    trimmedName,
                    null,
                    0,
                    null,
                    $"Workbook '{display}' could not be reached in Excel.",
                    null
                );
            }

            if (book.GetDispId("Queries") == DispId.Unknown)
            {
                return SerializeMutation(
                    false,
                    "open",
                    display,
                    trimmedName,
                    null,
                    0,
                    null,
                    "This version of Excel does not expose Workbook.Queries.",
                    null
                );
            }

            using var queries = book.GetObject("Queries");
            using var existing = queries is not null ? FindQueryByName(queries, trimmedName) : null;

            if (existing is null)
            {
                return SerializeMutation(
                    false,
                    "open",
                    display,
                    trimmedName,
                    null,
                    0,
                    null,
                    $"Query '{trimmedName}' was not found in '{display}'.",
                    null
                );
            }

            canonicalName = existing.GetString("Name") ?? trimmedName;
        }

        OpenOrActivatePowerQueryTab(canonicalName, projectId);
        return SerializeMutation(
            true,
            "open",
            display,
            canonicalName,
            null,
            0,
            "Opened Power Query code tab.",
            null,
            null
        );
    }

    private string HandlePowerQueryClose(string? projectArg, string? nameArg)
    {
        var trimmedName = nameArg?.Trim() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(trimmedName))
        {
            return SerializeMutation(
                false,
                "close",
                projectArg,
                nameArg,
                null,
                0,
                null,
                "Query name is required.",
                null
            );
        }

        if (!string.IsNullOrWhiteSpace(projectArg) && ResolveProjectIdForPowerQuery(projectArg) is null)
        {
            return SerializeMutation(
                false,
                "close",
                projectArg,
                trimmedName,
                null,
                0,
                null,
                $"Workbook project '{projectArg.Trim()}' was not found.",
                null
            );
        }

        ClosePowerQueryTab(trimmedName, projectArg);
        return SerializeMutation(
            true,
            "close",
            projectArg,
            trimmedName,
            null,
            0,
            "Closed Power Query code tab.",
            null,
            null
        );
    }

    private string HandlePowerQueryFastCombine(
        string? projectArg,
        IReadOnlyDictionary<string, string> args,
        string body
    )
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "fastCombine", projectArg, null, null, 0, null, parseError, null);
        }

        var requested = payload.FastCombine
            ?? ParseOptionalBool(args, "enabled")
            ?? ParseOptionalBool(args, "fastCombine");

        if (requested is null)
        {
            return SerializeMutation(
                false,
                "fastCombine",
                projectArg,
                null,
                null,
                0,
                null,
                "Pass enabled=1 or enabled=0.",
                null
            );
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "fastCombine",
                projectArg,
                null,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);

        if (book is null)
        {
            return SerializeMutation(
                false,
                "fastCombine",
                display,
                null,
                null,
                0,
                null,
                $"Workbook '{display}' could not be reached in Excel.",
                null
            );
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(
                false,
                "fastCombine",
                display,
                null,
                null,
                0,
                null,
                "This version of Excel does not expose Workbook.Queries.",
                null
            );
        }

        try
        {
            using var queries = book.GetObject("Queries");

            if (queries is null)
            {
                return SerializeMutation(
                    false,
                    "fastCombine",
                    display,
                    null,
                    null,
                    0,
                    null,
                    "Workbook.Queries returned null.",
                    null
                );
            }

            queries.SetBool("FastCombine", requested.Value);
            var stamp = AdvancePowerQueryStamp();
            var state = GatherPowerQuerySnapshot(null);
            BroadcastPowerQueryStamp(stamp);
            return SerializeMutation(
                true,
                "fastCombine",
                display,
                null,
                null,
                0,
                $"Set FastCombine={requested.Value} on '{display}'.",
                null,
                state
            );
        }

        catch (Exception ex)
        {
            return SerializeMutation(false, "fastCombine", display, null, null, 0, null, ex.Message, null);
        }
    }

    private string HandlePowerQueryCreate(string? projectArg, IReadOnlyDictionary<string, string> args, string body)
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "create", projectArg, null, null, 0, null, parseError, null);
        }

        var queryName = payload.Name?.Trim() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "create", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var formula = payload.Formula;

        if (string.IsNullOrWhiteSpace(formula))
        {
            formula = "let\r\n    Source = \"\"\r\nin\r\n    Source";
        }

        var description = payload.Description ?? string.Empty;
        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "create",
                projectArg,
                queryName,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);

        if (book is null)
        {
            return SerializeMutation(
                false,
                "create",
                display,
                queryName,
                null,
                0,
                null,
                $"Workbook '{display}' could not be reached in Excel.",
                null
            );
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(
                false,
                "create",
                display,
                queryName,
                null,
                0,
                null,
                "This version of Excel does not expose Workbook.Queries.",
                null
            );
        }

        try
        {
            using var queries = book.GetObject("Queries");

            if (queries is null)
            {
                return SerializeMutation(
                    false,
                    "create",
                    display,
                    queryName,
                    null,
                    0,
                    null,
                    "Workbook.Queries returned null.",
                    null
                );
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

            var openedTab = false;

            if (ParseOptionalBool(args, "open") == true)
            {
                OpenOrActivatePowerQueryTab(queryName, projectId, publish: false);
                openedTab = true;
            }

            var stamp = AdvancePowerQueryStamp();

            if (openedTab)
            {
                QueueOrPublishModulesForPq();
            }

            var state = GatherPowerQuerySnapshot(null);
            BroadcastPowerQueryStamp(stamp);
            return SerializeMutation(
                true,
                "create",
                display,
                queryName,
                null,
                0,
                $"Created query '{queryName}'.",
                null,
                state
            );
        }

        catch (Exception ex)
        {
            Log.Error($"powerquery create '{queryName}' failed: {ex.Message}");
            return SerializeMutation(false, "create", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private string HandlePowerQueryUpdate(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body
    )
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "update", projectArg, nameArg, null, 0, null, parseError, null);
        }

        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "update", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "update",
                projectArg,
                queryName,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);

        if (book is null)
        {
            return SerializeMutation(
                false,
                "update",
                display,
                queryName,
                null,
                0,
                null,
                $"Workbook '{display}' could not be reached in Excel.",
                null
            );
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(
                false,
                "update",
                display,
                queryName,
                null,
                0,
                null,
                "This version of Excel does not expose Workbook.Queries.",
                null
            );
        }

        var renamed = false;
        var mutated = false;
        var finalName = queryName;
        var canonicalForCatch = queryName;

        try
        {
            using var queries = book.GetObject("Queries");

            if (queries is null)
            {
                return SerializeMutation(
                    false,
                    "update",
                    display,
                    queryName,
                    null,
                    0,
                    null,
                    "Workbook.Queries returned null.",
                    null
                );
            }

            using var query = FindQueryByName(queries, queryName);

            if (query is null)
            {
                return SerializeMutation(
                    false,
                    "update",
                    display,
                    queryName,
                    null,
                    0,
                    null,
                    $"Query '{queryName}' was not found in '{display}'.",
                    null
                );
            }

            var canonicalName = query.GetString("Name") ?? queryName;
            canonicalForCatch = canonicalName;
            finalName = canonicalName;

            var candidateRename = !string.IsNullOrWhiteSpace(payload.NewName)
                && !string.Equals(payload.NewName.Trim(), canonicalName, StringComparison.Ordinal)
                ? payload.NewName.Trim()
                : null;

            // Validate target name conflicts BEFORE mutating Formula/Description so a failed rename leaves the query
            // untouched.
            if (
                candidateRename is not null
                    && !string.Equals(candidateRename, canonicalName, StringComparison.OrdinalIgnoreCase)
            )
            {
                using var clash = FindQueryByName(queries, candidateRename);

                if (clash is not null)
                {
                    return SerializeMutation(
                        false,
                        "update",
                        display,
                        canonicalName,
                        null,
                        0,
                        null,
                        $"A query named '{candidateRename}' already exists in '{display}'.",
                        null
                    );
                }
            }

            if (payload.Formula is not null)
            {
                query.SetString("Formula", payload.Formula);
                mutated = true;
            }

            if (payload.Description is not null)
            {
                query.SetString("Description", payload.Description);
                mutated = true;
            }

            if (candidateRename is not null)
            {
                query.SetString("Name", candidateRename);
                finalName = candidateRename;
                renamed = true;
                mutated = true;
                SyncConnectionsAfterRename(book, canonicalName, finalName);
            }

            var updatedRefs = 0;

            if (payload.RelatedUpdates is { Length: > 0 } related)
            {
                var relatedMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                foreach (var upd in related)
                {
                    if (!string.IsNullOrWhiteSpace(upd.Name))
                    {
                        relatedMap[upd.Name.Trim()] = upd.Formula;
                    }
                }

                if (relatedMap.Count > 0)
                {
                    var qCount = queries.GetInt32("Count");

                    for (var i = 1; i <= qCount && updatedRefs < relatedMap.Count; i++)
                    {
                        using var dep = queries.GetItem(i);
                        var depName = dep?.GetString("Name");

                        if (
                            dep is not null
                                && !string.IsNullOrWhiteSpace(depName)
                                && relatedMap.TryGetValue(depName, out var newFormula)
                        )
                        {
                            dep.SetString("Formula", newFormula);
                            updatedRefs++;
                            mutated = true;
                        }
                    }
                }
            }

            if (renamed)
            {
                RenamePowerQueryTab(canonicalName, finalName, projectId, publish: false);
                QueueOrPublishModulesForPq();
            }

            var stamp = AdvancePowerQueryStamp();
            var state = GatherPowerQuerySnapshot(null);
            BroadcastPowerQueryStamp(stamp);
            Log.Info($"powerquery update '{finalName}' in '{display}' succeeded (stamp {stamp})");
            return SerializeMutation(
                true,
                "update",
                display,
                canonicalName,
                renamed ? finalName : null,
                updatedRefs,
                renamed ? $"Renamed '{canonicalName}' to '{finalName}'." : $"Updated '{canonicalName}'.",
                null,
                state
            );
        }

        catch (Exception ex)
        {
            PowerQueryListReply? partialState = null;

            if (renamed)
            {
                RenamePowerQueryTab(canonicalForCatch, finalName, projectId, publish: false);
                QueueOrPublishModulesForPq();
            }

            if (mutated)
            {
                var partialStamp = AdvancePowerQueryStamp();
                partialState = GatherPowerQuerySnapshot(null);
                BroadcastPowerQueryStamp(partialStamp);
            }

            Log.Error($"powerquery update '{queryName}' failed: {ex.Message}");
            return SerializeMutation(
                false,
                "update",
                display,
                canonicalForCatch,
                renamed ? finalName : null,
                0,
                null,
                ex.Message,
                partialState
            );
        }
    }

    private static void SyncConnectionsAfterRename(DispatchObject book, string oldName, string newName)
    {
        var newCmdSql = PowerQueryConnectionString.BuildSelectCommandText(newName);

        try
        {
            if (book.GetDispId("Connections") != DispId.Unknown)
            {
                using var connections = book.GetObject("Connections");
                var count = connections?.GetInt32("Count") ?? 0;

                for (var i = 1; i <= count; i++)
                {
                    using var conn = connections!.GetItem(i);

                    if (conn is null)
                    {
                        continue;
                    }

                    var connName = conn.GetString("Name") ?? string.Empty;
                    var matched = TryExtractQueryNameFromConnection(conn, connName, out _, out _, readDetails: false);

                    if (!string.Equals(matched, oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    try
                    {
                        using var oledb = conn.GetObject("OLEDBConnection");

                        if (oledb is not null)
                        {
                            var connStr = oledb.GetString("Connection") ?? string.Empty;
                            var rewritten = PowerQueryConnectionString.RewriteLocation(connStr, newName);

                            if (!string.IsNullOrWhiteSpace(rewritten))
                            {
                                oledb.SetString("Connection", rewritten);
                            }

                            try
                            {
                                var hasCmdType = oledb.TryGetInt32("CommandType", out var cmdType);

                                if (hasCmdType && cmdType == 2)
                                {
                                    oledb.SetString("CommandText", newCmdSql);
                                }

                                else if (hasCmdType && cmdType == 3)
                                {
                                    oledb.SetString("CommandText", newName);
                                }

                                else
                                {
                                    var existingCmd = oledb
                                        .GetString("CommandText")
                                        ?.Trim()
                                        ?? string.Empty;

                                    if (existingCmd.StartsWith("SELECT ", StringComparison.OrdinalIgnoreCase))
                                    {
                                        oledb.SetString("CommandText", newCmdSql);
                                    }

                                    else if (string.Equals(existingCmd, oldName, StringComparison.OrdinalIgnoreCase))
                                    {
                                        oledb.SetString("CommandText", newName);
                                    }
                                }
                            }

                            catch
                            {
                                // CommandText may be read-only for Data Model connections.
                            }
                        }

                        if (string.Equals(connName, $"Query - {oldName}", StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                conn.SetString("Name", $"Query - {newName}");
                            }

                            catch
                            {
                                // Ignore if target connection name already exists.
                            }
                        }

                        else if (
                            string.Equals(connName, $"Query - {oldName} (Model)", StringComparison.OrdinalIgnoreCase)
                        )
                        {
                            try
                            {
                                conn.SetString("Name", $"Query - {newName} (Model)");
                            }

                            catch
                            {
                                // Ignore if target connection name already exists.
                            }
                        }
                    }

                    catch
                    {
                        // Best-effort connection sync.
                    }
                }
            }
        }

        catch
        {
            // Ignore connection sync errors; query rename itself succeeded.
        }
    }

    private string HandlePowerQueryDelete(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body
    )
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "delete", projectArg, nameArg, null, 0, null, parseError, null);
        }

        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "delete", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var deleteConnection = payload.DeleteConnection ?? false;

        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "delete",
                projectArg,
                queryName,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);

        if (book is null)
        {
            return SerializeMutation(
                false,
                "delete",
                display,
                queryName,
                null,
                0,
                null,
                $"Workbook '{display}' could not be reached in Excel.",
                null
            );
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(
                false,
                "delete",
                display,
                queryName,
                null,
                0,
                null,
                "This version of Excel does not expose Workbook.Queries.",
                null
            );
        }

        try
        {
            using var queries = book.GetObject("Queries");

            if (queries is null)
            {
                return SerializeMutation(
                    false,
                    "delete",
                    display,
                    queryName,
                    null,
                    0,
                    null,
                    "Workbook.Queries returned null.",
                    null
                );
            }

            using var query = FindQueryByName(queries, queryName);

            if (query is null)
            {
                return SerializeMutation(
                    false,
                    "delete",
                    display,
                    queryName,
                    null,
                    0,
                    null,
                    $"Query '{queryName}' was not found in '{display}'.",
                    null
                );
            }

            var canonicalName = query.GetString("Name") ?? queryName;
            var removedTables = 0;

            if (deleteConnection)
            {
                // Delete the query FIRST so a failure cannot prematurely destroy user worksheet tables.
                try
                {
                    query.Invoke("Delete", true);
                }

                catch
                {
                    // Older Excel 2016 builds take no argument on WorkbookQuery.Delete().
                    query.Invoke("Delete");
                }

                removedTables = DeleteQueryBackedListObjects(book, canonicalName);
                TryDeleteMatchingConnections(book, canonicalName);
            }

            else
            {
                query.Invoke("Delete");
            }

            var closedTab = ClosePowerQueryTab(canonicalName, projectId, publish: false);
            var stamp = AdvancePowerQueryStamp();

            if (closedTab)
            {
                QueueOrPublishModulesForPq();
            }

            var state = GatherPowerQuerySnapshot(null);
            BroadcastPowerQueryStamp(stamp);
            return SerializeMutation(
                true,
                "delete",
                display,
                canonicalName,
                null,
                0,
                $"Deleted query '{canonicalName}'.",
                null,
                state,
                removedTables > 0 ? removedTables : null
            );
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
            return SerializeMutation(
                false,
                "refresh",
                projectArg,
                null,
                null,
                0,
                null,
                "Query name is required.",
                null
            );
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "refresh",
                projectArg,
                queryName,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);

        if (book is null)
        {
            return SerializeMutation(
                false,
                "refresh",
                display,
                queryName,
                null,
                0,
                null,
                $"Workbook '{display}' could not be reached in Excel.",
                null
            );
        }

        _pqBlockingOpInFlight = true;

        try
        {
            // Refresh ALL matching connections (handles worksheetAndModel queries with both worksheet and model
            // connections).
            var matchingConns = FindAllMatchingConnections(book, queryName);

            if (matchingConns.Count > 0)
            {
                try
                {
                    foreach (var conn in matchingConns)
                    {
                        RefreshConnectionSynchronously(conn);
                    }
                }

                finally
                {
                    foreach (var conn in matchingConns)
                    {
                        conn.Dispose();
                    }
                }

                var stamp = AdvancePowerQueryStamp();
                var state = GatherPowerQuerySnapshot(null);
                BroadcastPowerQueryStamp(stamp);
                return SerializeMutation(
                    true,
                    "refresh",
                    display,
                    queryName,
                    null,
                    0,
                    $"Refreshed '{queryName}'.",
                    null,
                    state
                );
            }

            // Fallback to WorkbookQuery.Refresh() on newer Office 365 builds when no connection exists.
            if (book.GetDispId("Queries") != DispId.Unknown)
            {
                using var queries = book.GetObject("Queries");
                using var query = queries is not null ? FindQueryByName(queries, queryName) : null;

                if (query is null)
                {
                    return SerializeMutation(
                        false,
                        "refresh",
                        display,
                        queryName,
                        null,
                        0,
                        null,
                        $"Query '{queryName}' was not found in '{display}'.",
                        null
                    );
                }

                if (query.GetDispId("Refresh") != DispId.Unknown)
                {
                    query.Invoke("Refresh");
                    var stamp = AdvancePowerQueryStamp();
                    var state = GatherPowerQuerySnapshot(null);
                    BroadcastPowerQueryStamp(stamp);
                    return SerializeMutation(
                        true,
                        "refresh",
                        display,
                        queryName,
                        null,
                        0,
                        $"Refreshed '{queryName}'.",
                        null,
                        state
                    );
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
                null
            );
        }

        catch (Exception ex)
        {
            Log.Error($"powerquery refresh '{queryName}' failed: {ex.Message}");
            return SerializeMutation(false, "refresh", display, queryName, null, 0, null, ex.Message, null);
        }

        finally
        {
            _pqBlockingOpInFlight = false;
        }
    }

    private static void RefreshConnectionSynchronously(DispatchObject conn)
    {
        DispatchObject? oledb = null;
        var prevBg = false;
        var changedBg = false;

        try
        {
            if (conn.GetDispId("OLEDBConnection") != DispId.Unknown)
            {
                oledb = conn.GetObject("OLEDBConnection");

                if (oledb is not null && oledb.TryGetBool("BackgroundQuery", out prevBg) && prevBg)
                {
                    try
                    {
                        oledb.SetBool("BackgroundQuery", false);
                        changedBg = true;
                    }

                    catch
                    {
                        // Some Data Model connections disallow toggling BackgroundQuery.
                    }
                }
            }

            conn.Invoke("Refresh");
        }

        finally
        {
            if (changedBg && oledb is not null)
            {
                try
                {
                    oledb.SetBool("BackgroundQuery", prevBg);
                }

                catch
                {
                    // Best-effort restore.
                }
            }

            oledb?.Dispose();
        }
    }

    private string HandlePowerQueryRefreshAll(string? projectArg)
    {
        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "refreshAll",
                projectArg,
                null,
                null,
                0,
                null,
                "Workbook project was not found.",
                null
            );
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);

        if (book is null)
        {
            return SerializeMutation(
                false,
                "refreshAll",
                display,
                null,
                null,
                0,
                null,
                $"Workbook '{display}' could not be reached in Excel.",
                null
            );
        }

        _pqBlockingOpInFlight = true;

        try
        {
            book.Invoke("RefreshAll");

            if (_hostApp is not null && _hostApp.GetDispId("CalculateUntilAsyncQueriesDone") != DispId.Unknown)
            {
                try
                {
                    _hostApp.Invoke("CalculateUntilAsyncQueriesDone");
                }

                catch
                {
                    // Older Excel builds or non-async connections may ignore this.
                }
            }

            var stamp = AdvancePowerQueryStamp();
            var state = GatherPowerQuerySnapshot(null);
            BroadcastPowerQueryStamp(stamp);
            return SerializeMutation(
                true,
                "refreshAll",
                display,
                null,
                null,
                0,
                $"Refreshed all queries on '{display}'.",
                null,
                state
            );
        }

        catch (Exception ex)
        {
            Log.Error($"powerquery refreshAll on '{display}' failed: {ex.Message}");
            return SerializeMutation(false, "refreshAll", display, null, null, 0, null, ex.Message, null);
        }

        finally
        {
            _pqBlockingOpInFlight = false;
        }
    }
}
