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
    private string HandlePowerQueryLoad(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body
    )
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "load", projectArg, nameArg, null, 0, null, parseError, null);
        }

        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim() ?? string.Empty;

        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "load", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var rawTarget = (payload.Target ?? "worksheet")
            .Trim()
            .ToLowerInvariant();
        var normalizedTarget = rawTarget switch
        {
            "worksheet" or "table" => "worksheet",
            "model" or "datamodel" => "dataModel",
            "worksheetandmodel" or "both" => "worksheetAndModel",
            "connectiononly" => "connectionOnly",
            _ => null
        };

        if (normalizedTarget is null)
        {
            return SerializeMutation(
                false,
                "load",
                projectArg,
                queryName,
                null,
                0,
                null,
                $"Unknown load target '{rawTarget}'. Use worksheet, dataModel (or model), worksheetAndModel, or connectionOnly.",
                null
            );
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);

        if (projectId is null)
        {
            return SerializeMutation(
                false,
                "load",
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
                "load",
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
                "load",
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
            using var existingQuery = queries is not null ? FindQueryByName(queries, queryName) : null;

            if (existingQuery is null)
            {
                return SerializeMutation(
                    false,
                    "load",
                    display,
                    queryName,
                    null,
                    0,
                    null,
                    $"Query '{queryName}' was not found in '{display}'.",
                    null
                );
            }

            var canonicalName = existingQuery.GetString("Name") ?? queryName;
            var connStr = PowerQueryConnectionString.BuildMashupConnectionString(canonicalName);
            var cmdSql = PowerQueryConnectionString.BuildSelectCommandText(canonicalName);

            if (normalizedTarget == "connectionOnly")
            {
                var removedTables = DeleteQueryBackedListObjects(book, canonicalName);
                TryDeleteMatchingConnections(book, canonicalName);
                var stamp = AdvancePowerQueryStamp();
                var state = GatherPowerQuerySnapshot(null);
                BroadcastPowerQueryStamp(stamp);
                return SerializeMutation(
                    true,
                    "load",
                    display,
                    canonicalName,
                    null,
                    0,
                    removedTables > 0
                        ? $"Switched '{canonicalName}' to connectionOnly (removed {removedTables} worksheet table{(removedTables == 1 ? "" : "s")})."
                        : $"Switched '{canonicalName}' to connectionOnly.",
                    null,
                    state,
                    removedTables
                );
            }

            if (normalizedTarget == "dataModel")
            {
                using var connections = book.GetObject("Connections");

                if (connections is null)
                {
                    return SerializeMutation(
                        false,
                        "load",
                        display,
                        canonicalName,
                        null,
                        0,
                        null,
                        "Workbook.Connections returned null.",
                        null
                    );
                }

                // Reuse an existing Data Model connection when present so Excel does not create
                // a duplicate "<Name> 1" ModelTable and break existing DAX measures/relationships.
                var desiredName = $"Query - {canonicalName}";
                using var existingModel = FindExistingModelConnection(connections, canonicalName);
                DispatchObject? added = null;
                var modelCommitted = false;
                var removedTables = 0;
                _pqBlockingOpInFlight = true;

                try
                {
                    if (existingModel is not null)
                    {
                        RefreshConnectionSynchronously(existingModel);

                        var existingName = existingModel.GetString("Name") ?? desiredName;
                        removedTables = DeleteQueryBackedListObjects(book, canonicalName);
                        TryDeleteMatchingConnections(book, canonicalName, excludeConnectionName: existingName);

                        if (!string.Equals(existingName, desiredName, StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                existingModel.SetString("Name", desiredName);
                            }

                            catch { }
                        }

                        modelCommitted = true;
                    }

                    else
                    {
                        // Create and refresh the new Data Model connection before removing existing
                        // ListObjects or connections, so a failed M/credential refresh leaves prior
                        // destinations intact.
                        var stagingName = HasConnectionNamed(connections, desiredName)
                            ? BuildUniqueConnectionName(canonicalName)
                            : desiredName;

                        added = connections.CallAddModelConnection(
                            stagingName,
                            $"Connection to the '{canonicalName}' query in the workbook.",
                            connStr,
                            cmdSql,
                            2,
                            true,
                            false
                        );

                        if (added is null)
                        {
                            return SerializeMutation(
                                false,
                                "load",
                                display,
                                canonicalName,
                                null,
                                0,
                                null,
                                "Workbook.Connections.Add2 returned null; existing load targets were kept.",
                                null
                            );
                        }

                        RefreshConnectionSynchronously(added);

                        var actualAddedName = added.GetString("Name") ?? stagingName;
                        removedTables = DeleteQueryBackedListObjects(book, canonicalName);
                        TryDeleteMatchingConnections(book, canonicalName, excludeConnectionName: actualAddedName);

                        if (!string.Equals(actualAddedName, desiredName, StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                added.SetString("Name", desiredName);
                            }

                            catch { }
                        }

                        modelCommitted = true;
                    }
                }

                finally
                {
                    _pqBlockingOpInFlight = false;

                    if (!modelCommitted && added is not null)
                    {
                        try
                        {
                            added.Invoke("Delete");
                        }

                        catch { }
                    }

                    added?.Dispose();
                }

                var stamp = AdvancePowerQueryStamp();
                var state = GatherPowerQuerySnapshot(null);
                BroadcastPowerQueryStamp(stamp);
                return SerializeMutation(
                    true,
                    "load",
                    display,
                    canonicalName,
                    null,
                    0,
                    $"Loaded '{canonicalName}' to the Data Model.",
                    null,
                    state,
                    removedTables > 0 ? removedTables : null
                );
            }

            // normalizedTarget == "worksheet" | "worksheetAndModel"
            var requestedSheet = payload.Sheet?.Trim();
            var requestedCell = string.IsNullOrWhiteSpace(payload.Cell) ? "A1" : payload.Cell.Trim();
            var requestedTable = payload.TableName?.Trim();

            // When no explicit destination worksheet is requested, reuse an existing query-backed
            // ListObject for this query in place rather than adding duplicate worksheets and tables.
            string? existingSheetName = null;
            string? existingCell = null;
            using var existingListObj = string.IsNullOrWhiteSpace(requestedSheet)
                ? TryFindExistingQueryListObject(book, canonicalName, out existingSheetName, out existingCell)
                : null;

            if (existingListObj is not null)
            {
                var reusedSheetName = existingSheetName!;
                var reusedCell = existingCell!;
                DispatchObject? reusedWorksheetConn = null;
                DispatchObject? reusedAddedModel = null;
                var reusedCommitted = false;
                _pqBlockingOpInFlight = true;

                try
                {
                    if (
                        !string.IsNullOrWhiteSpace(requestedTable)
                        && !string.Equals(
                            existingListObj.GetString("Name"),
                            requestedTable,
                            StringComparison.OrdinalIgnoreCase
                        )
                    )
                    {
                        existingListObj.SetString("Name", requestedTable);
                    }

                    using var qt = existingListObj.GetObject("QueryTable");

                    if (qt is not null)
                    {
                        try
                        {
                            reusedWorksheetConn = qt.GetObject("WorkbookConnection");
                        }

                        catch { }

                        qt.SetInt32("CommandType", 2); // xlCmdSql
                        qt.SetString("CommandText", cmdSql);
                        qt.SetBool("BackgroundQuery", false);
                        qt.Invoke("Refresh", false);

                        if (reusedWorksheetConn is null)
                        {
                            try
                            {
                                reusedWorksheetConn = qt.GetObject("WorkbookConnection");
                            }

                            catch { }
                        }
                    }

                    if (normalizedTarget == "worksheetAndModel")
                    {
                        using var connections = book.GetObject("Connections");

                        if (connections is not null)
                        {
                            using var existingModel = FindExistingModelConnection(connections, canonicalName);

                            if (existingModel is not null)
                            {
                                RefreshConnectionSynchronously(existingModel);
                            }

                            else
                            {
                                var modelConnName = HasConnectionNamed(connections, $"Query - {canonicalName} (Model)")
                                    ? BuildUniqueConnectionName(canonicalName)
                                    : $"Query - {canonicalName} (Model)";
                                reusedAddedModel = connections.CallAddModelConnection(
                                    modelConnName,
                                    $"Data Model connection to the '{canonicalName}' query in the workbook.",
                                    connStr,
                                    cmdSql,
                                    2,
                                    true,
                                    false
                                );

                                if (reusedAddedModel is not null)
                                {
                                    RefreshConnectionSynchronously(reusedAddedModel);
                                }
                            }
                        }
                    }

                    else
                    {
                        var keepConnName = reusedWorksheetConn?.GetString("Name");
                        TryDeleteMatchingConnections(
                            book,
                            canonicalName,
                            excludeConnectionName: keepConnName,
                            onlyInModel: true
                        );
                    }

                    reusedCommitted = true;
                }

                finally
                {
                    _pqBlockingOpInFlight = false;

                    if (!reusedCommitted && reusedAddedModel is not null)
                    {
                        try
                        {
                            reusedAddedModel.Invoke("Delete");
                        }

                        catch { }
                    }

                    reusedAddedModel?.Dispose();
                    reusedWorksheetConn?.Dispose();
                }

                var reusedStamp = AdvancePowerQueryStamp();
                var reusedSnap = GatherPowerQuerySnapshot(null);
                BroadcastPowerQueryStamp(reusedStamp);
                return SerializeMutation(
                    true,
                    "load",
                    display,
                    canonicalName,
                    null,
                    0,
                    normalizedTarget == "worksheetAndModel"
                        ? $"Loaded '{canonicalName}' to worksheet '{reusedSheetName}' at {reusedCell} and the Data Model."
                        : $"Loaded '{canonicalName}' to worksheet '{reusedSheetName}' at {reusedCell}.",
                    null,
                    reusedSnap
                );
            }

            using var sheet = FindOrCreateWorksheet(
                book,
                requestedSheet,
                out var sheetName,
                out var createdSheet,
                out var sheetError
            );

            if (sheet is null)
            {
                return SerializeMutation(
                    false,
                    "load",
                    display,
                    canonicalName,
                    null,
                    0,
                    null,
                    sheetError ?? "Could not resolve or create destination worksheet.",
                    null
                );
            }

            DispatchObject? listObj = null;
            DispatchObject? addedWorksheetConn = null;
            DispatchObject? addedModel = null;
            var committed = false;
            _pqBlockingOpInFlight = true;

            try
            {
                using var destRange = sheet.CallObject("Range", requestedCell);

                if (destRange is null)
                {
                    return SerializeMutation(
                        false,
                        "load",
                        display,
                        canonicalName,
                        null,
                        0,
                        null,
                        $"Invalid destination cell '{requestedCell}'.",
                        null
                    );
                }

                using var listObjects = sheet.GetObject("ListObjects");

                if (listObjects is null)
                {
                    return SerializeMutation(
                        false,
                        "load",
                        display,
                        canonicalName,
                        null,
                        0,
                        null,
                        "Worksheet.ListObjects returned null.",
                        null
                    );
                }

                listObj = listObjects.CallAddExternalListObject(0, connStr, 1, destRange);

                if (listObj is null)
                {
                    return SerializeMutation(
                        false,
                        "load",
                        display,
                        canonicalName,
                        null,
                        0,
                        null,
                        "ListObjects.Add returned null.",
                        null
                    );
                }

                if (!string.IsNullOrWhiteSpace(requestedTable))
                {
                    listObj.SetString("Name", requestedTable);
                }

                using var qt = listObj.GetObject("QueryTable");

                if (qt is not null)
                {
                    try
                    {
                        addedWorksheetConn = qt.GetObject("WorkbookConnection");
                    }

                    catch { }

                    qt.SetInt32("CommandType", 2); // xlCmdSql
                    qt.SetString("CommandText", cmdSql);
                    qt.SetBool("BackgroundQuery", false);
                    qt.Invoke("Refresh", false);

                    if (addedWorksheetConn is null)
                    {
                        try
                        {
                            addedWorksheetConn = qt.GetObject("WorkbookConnection");
                        }

                        catch { }
                    }
                }

                if (normalizedTarget == "worksheetAndModel")
                {
                    using var connections = book.GetObject("Connections");

                    if (connections is not null)
                    {
                        // Reuse an existing Data Model connection for this query when present,
                        // avoiding COM duplicate-name failures on re-load.
                        using var existingModel = FindExistingModelConnection(connections, canonicalName);

                        if (existingModel is not null)
                        {
                            RefreshConnectionSynchronously(existingModel);
                        }

                        else
                        {
                            var modelConnName = HasConnectionNamed(connections, $"Query - {canonicalName} (Model)")
                                ? BuildUniqueConnectionName(canonicalName)
                                : $"Query - {canonicalName} (Model)";
                            addedModel = connections.CallAddModelConnection(
                                modelConnName,
                                $"Data Model connection to the '{canonicalName}' query in the workbook.",
                                connStr,
                                cmdSql,
                                2,
                                true,
                                false
                            );

                            if (addedModel is not null)
                            {
                                RefreshConnectionSynchronously(addedModel);
                            }
                        }
                    }
                }

                else
                {
                    // Switching to worksheet-only: remove any stale Data Model connections
                    // from a prior dataModel / worksheetAndModel load.
                    var keepConnName = addedWorksheetConn?.GetString("Name");
                    TryDeleteMatchingConnections(
                        book,
                        canonicalName,
                        excludeConnectionName: keepConnName,
                        onlyInModel: true
                    );
                }

                committed = true;
            }

            finally
            {
                _pqBlockingOpInFlight = false;

                if (!committed)
                {
                    if (addedModel is not null)
                    {
                        try
                        {
                            addedModel.Invoke("Delete");
                        }

                        catch { }
                    }

                    if (addedWorksheetConn is null && listObj is not null)
                    {
                        try
                        {
                            using var rollbackQt = listObj.GetObject("QueryTable");

                            if (rollbackQt is not null)
                            {
                                addedWorksheetConn = rollbackQt.GetObject("WorkbookConnection");
                            }
                        }

                        catch
                        {
                            // Best-effort connection lookup before deleting ListObject.
                        }
                    }

                    if (listObj is not null)
                    {
                        try
                        {
                            listObj.Invoke("Delete");
                        }

                        catch { }
                    }

                    if (addedWorksheetConn is not null)
                    {
                        try
                        {
                            addedWorksheetConn.Invoke("Delete");
                        }

                        catch { }
                    }

                    if (createdSheet)
                    {
                        TryDeleteWorksheetQuietly(sheet);
                    }
                }

                addedModel?.Dispose();
                addedWorksheetConn?.Dispose();
                listObj?.Dispose();
            }

            var stampAfter = AdvancePowerQueryStamp();
            var snapAfter = GatherPowerQuerySnapshot(null);
            BroadcastPowerQueryStamp(stampAfter);
            return SerializeMutation(
                true,
                "load",
                display,
                canonicalName,
                null,
                0,
                normalizedTarget == "worksheetAndModel"
                    ? $"Loaded '{canonicalName}' to worksheet '{sheetName}' at {requestedCell} and the Data Model."
                    : $"Loaded '{canonicalName}' to worksheet '{sheetName}' at {requestedCell}.",
                null,
                snapAfter
            );
        }

        catch (Exception ex)
        {
            Log.Error($"powerquery load '{queryName}' ({normalizedTarget}) failed: {ex.Message}");
            return SerializeMutation(false, "load", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private void TryDeleteWorksheetQuietly(DispatchObject sheet)
    {
        var prevAlerts = true;
        var changedAlerts = false;

        try
        {
            if (_hostApp is not null && _hostApp.TryGetBool("DisplayAlerts", out prevAlerts) && prevAlerts)
            {
                _hostApp.SetBool("DisplayAlerts", false);
                changedAlerts = true;
            }

            try
            {
                sheet.Invoke("Delete");
            }

            catch
            {
                // If sheet was xlSheetVeryHidden, unhide momentarily before deleting.
                sheet.SetInt32("Visible", -1);
                sheet.Invoke("Delete");
            }
        }

        catch
        {
            // Ignore cleanup failure if workbook has only one sheet or is protected.
        }

        finally
        {
            if (changedAlerts && _hostApp is not null)
            {
                try
                {
                    _hostApp.SetBool("DisplayAlerts", prevAlerts);
                }

                catch
                {
                    // Best-effort restore.
                }
            }
        }
    }

    private DispatchObject? FindOrCreateWorksheet(
        DispatchObject book,
        string? requestedSheet,
        out string sheetName,
        out bool createdSheet,
        out string? error
    )
    {
        sheetName = string.Empty;
        createdSheet = false;
        error = null;
        using var sheets = book.GetObject("Worksheets");

        if (sheets is null)
        {
            error = "Workbook.Worksheets returned null.";
            return null;
        }

        if (!string.IsNullOrWhiteSpace(requestedSheet))
        {
            string? matchedName = null;
            var existing = sheets.FirstItemMatching(candidate =>
            {
                var name = candidate.GetString("Name") ?? string.Empty;

                if (!string.Equals(name, requestedSheet, StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }

                matchedName = name;
                return true;
            });

            if (existing is not null)
            {
                sheetName = matchedName ?? requestedSheet;
                return existing;
            }
        }

        var added = sheets.CallObject("Add");

        if (added is null)
        {
            error = "Worksheets.Add returned null.";
            return null;
        }

        var transferredAdded = false;

        try
        {
            createdSheet = true;

            if (!string.IsNullOrWhiteSpace(requestedSheet))
            {
                try
                {
                    added.SetString("Name", requestedSheet);
                }

                catch (Exception ex)
                {
                    TryDeleteWorksheetQuietly(added);
                    createdSheet = false;
                    error = $"Invalid or unavailable worksheet name '{requestedSheet}': {ex.Message}";
                    return null;
                }
            }

            sheetName = added.GetString("Name") ?? requestedSheet ?? "Sheet";
            transferredAdded = true;
            return added;
        }

        finally
        {
            if (!transferredAdded)
            {
                added.Dispose();
            }
        }
    }

    private static DispatchObject? TryFindExistingQueryListObject(
        DispatchObject book,
        string queryName,
        out string? sheetName,
        out string? topLeftCell
    )
    {
        sheetName = null;
        topLeftCell = null;

        try
        {
            using var sheets = book.GetObject("Worksheets");

            if (sheets is null)
            {
                return null;
            }

            var sheetCount = sheets.GetInt32("Count");

            for (var s = 1; s <= sheetCount; s++)
            {
                using var sheet = sheets.GetItem(s);

                if (sheet is null)
                {
                    continue;
                }

                var wsName = sheet.GetString("Name") ?? string.Empty;
                using var listObjects = sheet.GetObject("ListObjects");

                if (listObjects is null)
                {
                    continue;
                }

                var foundLo = listObjects.FirstItemMatching(lo =>
                {
                    if (lo.TryGetInt32("SourceType", out var sourceType) && sourceType != 0 && sourceType != 3)
                    {
                        return false;
                    }

                    try
                    {
                        using var qt = lo.GetObject("QueryTable");

                        if (qt is null)
                        {
                            return false;
                        }

                        var matched = TryExtractQueryNameFromQueryTable(qt, out _, out _, out _, readDetails: false);
                        return string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase);
                    }

                    catch
                    {
                        return false;
                    }
                });

                if (foundLo is not null)
                {
                    sheetName = wsName;
                    var cell = "A1";

                    try
                    {
                        using var loRange = foundLo.GetObject("Range");
                        using var firstCell = loRange?.CallObject("Cells", 1, 1);
                        var rawAddr = firstCell
                            ?.GetString("Address")
                            ?.Replace("$", string.Empty, StringComparison.Ordinal);

                        if (!string.IsNullOrWhiteSpace(rawAddr))
                        {
                            cell = rawAddr;
                        }
                    }

                    catch
                    {
                        // Default to A1 when range metadata is unavailable.
                    }

                    topLeftCell = cell;
                    return foundLo;
                }
            }
        }

        catch
        {
            // Fall back to creating a fresh worksheet/table if scanning fails.
        }

        return null;
    }

    private static int DeleteQueryBackedListObjects(DispatchObject book, string queryName)
    {
        var removed = 0;

        try
        {
            using var sheets = book.GetObject("Worksheets");

            if (sheets is null)
            {
                return 0;
            }

            var sheetCount = sheets.GetInt32("Count");

            for (var s = 1; s <= sheetCount; s++)
            {
                using var sheet = sheets.GetItem(s);

                if (sheet is null)
                {
                    continue;
                }

                using var listObjects = sheet.GetObject("ListObjects");

                if (listObjects is null)
                {
                    continue;
                }

                var loCount = listObjects.GetInt32("Count");

                for (var i = loCount; i >= 1; i--)
                {
                    using var lo = listObjects.GetItem(i);

                    if (lo is null)
                    {
                        continue;
                    }

                    if (lo.TryGetInt32("SourceType", out var sourceType) && sourceType != 0 && sourceType != 3)
                    {
                        continue;
                    }

                    try
                    {
                        using var qt = lo.GetObject("QueryTable");

                        if (qt is null)
                        {
                            continue;
                        }

                        var matched = TryExtractQueryNameFromQueryTable(qt, out _, out _, out _, readDetails: false);

                        if (string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase))
                        {
                            lo.Invoke("Delete");
                            removed++;
                        }
                    }

                    catch
                    {
                        // Skip unreadable external ListObjects cleanly.
                    }
                }
            }
        }

        catch
        {
            // Ignore worksheet enumeration issues during best-effort unload.
        }

        return removed;
    }

    private static bool? ParseOptionalBool(IReadOnlyDictionary<string, string> args, string key)
    {
        if (!args.TryGetValue(key, out var raw) || string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        return raw
            .Trim()
            .ToLowerInvariant() switch
        {
            "1" or "true" or "yes" or "on" => true,
            "0" or "false" or "no" or "off" => false,
            _ => null
        };
    }

    private static int? ParseOptionalInt(IReadOnlyDictionary<string, string> args, string key)
    {
        if (!args.TryGetValue(key, out var raw) || string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        return int.TryParse(raw.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
            ? parsed
            : null;
    }

    private static (PowerQueryWriteBody Payload, string? ParseError) ParseWritePayloadStrict(
        IReadOnlyDictionary<string, string> args,
        string body
    )
    {
        var (parsed, bodyErr) = ParseWriteBodyStrict(body);
        var rawFormula = parsed is null && bodyErr is null && !string.IsNullOrWhiteSpace(body) ? body : null;

        args.TryGetValue("name", out var qName);
        args.TryGetValue("newName", out var qNewName);
        args.TryGetValue("description", out var qDesc);
        args.TryGetValue("target", out var qTarget);
        args.TryGetValue("sheet", out var qSheet);
        args.TryGetValue("cell", out var qCell);
        args.TryGetValue("tableName", out var qTable);
        args.TryGetValue("step", out var qStep);
        args.TryGetValue("mode", out var qMode);

        string? drillErr = null;
        PowerQueryDrillStepInput[]? drillFromArgs = null;

        if (
            parsed?.DrillPath is null
                && args.TryGetValue("drillPath", out var qDrill)
                && !string.IsNullOrWhiteSpace(qDrill)
        )
        {
            try
            {
                drillFromArgs = JsonSerializer.Deserialize(
                    qDrill,
                    PowerQueryJsonContext.Default.PowerQueryDrillStepInputArray
                );

                if (drillFromArgs is null)
                {
                    drillErr = "Invalid drillPath JSON array.";
                }
            }

            catch (JsonException ex)
            {
                drillErr = $"Invalid drillPath JSON: {ex.Message}";
            }
        }

        var payload = new PowerQueryWriteBody(
            Name: !string.IsNullOrWhiteSpace(qName) ? qName : parsed?.Name,
            NewName: !string.IsNullOrWhiteSpace(qNewName) ? qNewName : parsed?.NewName,
            Formula: parsed?.Formula ?? rawFormula,
            Description: qDesc ?? parsed?.Description,
            DeleteConnection: ParseOptionalBool(args, "deleteConnection") ?? parsed?.DeleteConnection,
            RewriteReferences: ParseOptionalBool(args, "rewriteReferences") ?? parsed?.RewriteReferences,
            RelatedUpdates: parsed?.RelatedUpdates,
            Target: !string.IsNullOrWhiteSpace(qTarget) ? qTarget : parsed?.Target,
            Sheet: !string.IsNullOrWhiteSpace(qSheet) ? qSheet : parsed?.Sheet,
            Cell: !string.IsNullOrWhiteSpace(qCell) ? qCell : parsed?.Cell,
            TableName: !string.IsNullOrWhiteSpace(qTable) ? qTable : parsed?.TableName,
            Step: !string.IsNullOrWhiteSpace(qStep) ? qStep : parsed?.Step,
            MaxRows: ParseOptionalInt(args, "maxRows") ?? parsed?.MaxRows,
            MaxColumns: ParseOptionalInt(args, "maxColumns") ?? parsed?.MaxColumns,
            Mode: !string.IsNullOrWhiteSpace(qMode) ? qMode : parsed?.Mode,
            DrillPath: parsed?.DrillPath ?? drillFromArgs,
            FastCombine: ParseOptionalBool(args, "fastCombine") ?? parsed?.FastCombine
        );

        return (payload, bodyErr ?? drillErr);
    }

    private static (PowerQueryWriteBody? Body, string? Error) ParseWriteBodyStrict(string body)
    {
        if (
            string.IsNullOrWhiteSpace(body)
            || !body
                .TrimStart()
                .StartsWith('{')
        )
        {
            return (null, null);
        }

        var hasKnownKey = false;

        try
        {
            using var doc = JsonDocument.Parse(body);

            if (doc.RootElement.ValueKind != JsonValueKind.Object)
            {
                return (null, null);
            }

            // Only treat a JSON object body as PowerQueryWriteBody when it contains at least one known field.
            // This preserves valid M list literals like `{1, 2, 3}` or `{}` as raw formulas.
            foreach (var prop in doc.RootElement.EnumerateObject())
            {
                if (KnownWriteBodyKeys.Contains(prop.Name))
                {
                    hasKnownKey = true;
                    break;
                }
            }

            if (!hasKnownKey)
            {
                return (null, null);
            }
        }

        catch (JsonException ex)
        {
            // M list literals like `{1, 2, 3}` or `{"a", "b"}` never contain `"key":` after `{`. If the body clearly
            // starts as a JSON object (`{ "key": ...`), refuse malformed JSON instead of treating it as raw M.
            if (LooksLikeJsonObjectSyntax(body))
            {
                return (null, $"Invalid JSON Power Query request body: {ex.Message}");
            }

            return (null, null);
        }

        catch
        {
            // Not valid JSON (e.g. M list literal `{1, 2, 3}`): treat as raw M text.
            return (null, null);
        }

        try
        {
            var deserialized = JsonSerializer.Deserialize(body, PowerQueryJsonContext.Default.PowerQueryWriteBody);
            return (deserialized, deserialized is null ? "JSON write body deserialized to null." : null);
        }

        catch (JsonException ex)
        {
            return (null, $"Invalid JSON Power Query request body: {ex.Message}");
        }
    }

    private static bool LooksLikeJsonObjectSyntax(string body)
    {
        var span = body
            .AsSpan()
            .TrimStart();

        if (span.Length < 4 || span[0] != '{')
        {
            return false;
        }

        var i = 1;

        while (i < span.Length && char.IsWhiteSpace(span[i])) i++;

        if (i >= span.Length || span[i] != '"')
        {
            return false;
        }

        i++;

        while (i < span.Length)
        {
            var c = span[i];

            if (c == '\\')
            {
                i += 2;
                continue;
            }

            if (c == '"')
            {
                i++;
                break;
            }

            i++;
        }

        while (i < span.Length && char.IsWhiteSpace(span[i])) i++;

        return i < span.Length && span[i] == ':';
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
        PowerQueryListReply? state,
        int? removedTables = null
    ) =>
        JsonSerializer.Serialize(
            new PowerQueryMutationReply(
                ok,
                action,
                project,
                queryName,
                newName,
                updatedReferences,
                detail,
                refusal,
                state,
                removedTables
            ),
            PowerQueryJsonContext.Default.PowerQueryMutationReply
        );
}
