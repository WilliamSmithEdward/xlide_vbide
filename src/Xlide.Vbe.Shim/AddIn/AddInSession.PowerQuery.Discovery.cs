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
    private List<string> GetOrderedPowerQueryProjectIds(string? targetProjectId)
    {
        if (targetProjectId is not null)
        {
            return [targetProjectId];
        }

        var ids = _projectNames.Keys
            .OrderBy(static k => k, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (!string.IsNullOrWhiteSpace(_shownProject))
        {
            var idx = ids.FindIndex(id => string.Equals(id, _shownProject, StringComparison.OrdinalIgnoreCase));

            if (idx > 0)
            {
                var shown = ids[idx];
                ids.RemoveAt(idx);
                ids.Insert(0, shown);
            }
        }

        return ids;
    }

    private Dictionary<string, DispatchObject> SnapshotOpenWorkbooks()
    {
        var map = new Dictionary<string, DispatchObject>(StringComparer.OrdinalIgnoreCase);

        for (var attempt = 0; attempt < 2; attempt++)
        {
            try
            {
                _hostApp ??= HostApplication.Find();

                if (_hostApp is null)
                {
                    return map;
                }

                using var workbooks = _hostApp.GetObject("Workbooks");

                if (workbooks is null)
                {
                    return map;
                }

                workbooks.WithItemBrokenDispatchFallback(Core.Editor.ExcelDispatchIds.TryResolveWorkbookFallback);
                var count = workbooks.GetInt32("Count");

                for (var i = 1; i <= count; i++)
                {
                    var book = workbooks.GetItem(i);

                    if (book is null)
                    {
                        continue;
                    }

                    var transferred = false;

                    try
                    {
                        var name = book.GetString("Name");

                        if (!string.IsNullOrWhiteSpace(name) && !map.ContainsKey(name))
                        {
                            map[name] = book;
                            transferred = true;
                        }
                    }

                    catch (Exception)
                    {
                        // Skip an unreadable workbook rather than discarding healthy siblings (#670).
                    }

                    finally
                    {
                        if (!transferred)
                        {
                            book.Dispose();
                        }
                    }
                }

                return map;
            }

            catch
            {
                DisposeWorkbookMap(map);
                _hostApp?.Dispose();
                _hostApp = null;
            }
        }

        return map;
    }

    private static void DisposeWorkbookMap(Dictionary<string, DispatchObject> map)
    {
        foreach (var book in map.Values)
        {
            book.Dispose();
        }

        map.Clear();
    }

    private PowerQueryListReply GatherPowerQuerySnapshot(string? projectFilter)
    {
        var results = new List<PowerQueryWorkbookReply>();
        var explicitProject = !string.IsNullOrWhiteSpace(projectFilter);
        var targetProjectId = explicitProject ? ResolveProjectIdForPowerQuery(projectFilter) : null;

        if (explicitProject && targetProjectId is null)
        {
            return new PowerQueryListReply(
                false,
                true,
                HostApp.Name,
                Volatile.Read(ref _pqStamp),
                [],
                $"Workbook project '{projectFilter!.Trim()}' was not found."
            );
        }

        var projectIds = GetOrderedPowerQueryProjectIds(targetProjectId);
        var openBooks = SnapshotOpenWorkbooks();
        var anySupported = false;

        try
        {
            foreach (var projectId in projectIds)
            {
                var display = DisplayFromProjectId(projectId);

                if (string.IsNullOrWhiteSpace(display) || IsProjectIgnored(projectId, display))
                {
                    continue;
                }

                if (!openBooks.TryGetValue(display, out var book))
                {
                    // Add-ins (.xlam) or hidden workbooks may not appear in Workbooks; skip silently unless explicitly
                    // targeted.
                    if (targetProjectId is not null)
                    {
                        results.Add(
                            new PowerQueryWorkbookReply(
                                projectId,
                                display,
                                false,
                                false,
                                [],
                                [],
                                $"Workbook '{display}' could not be reached in Excel."
                            )
                        );
                    }

                    continue;
                }

                if (book.GetDispId("Queries") == DispId.Unknown)
                {
                    results.Add(
                        new PowerQueryWorkbookReply(
                            projectId,
                            display,
                            false,
                            false,
                            [],
                            [],
                            "This version of Excel does not expose Workbook.Queries."
                        )
                    );
                    continue;
                }

                anySupported = true;
                results.Add(ReadWorkbookPowerQueries(book, projectId, display));
            }
        }

        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new PowerQueryListReply(
            true,
            anySupported || results.Count == 0,
            HostApp.Name,
            Volatile.Read(ref _pqStamp),
            [.. results],
            null
        );
    }

    private static PowerQueryWorkbookReply ReadWorkbookPowerQueries(
        DispatchObject book,
        string projectId,
        string display
    )
    {
        try
        {
            var fastCombine = false;
            var rawQueries = new List<(string Name, string Formula, string Description)>();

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

                        if (string.IsNullOrWhiteSpace(name) || IsTransientPreviewQueryName(name))
                        {
                            continue;
                        }

                        var formula = query.GetString("Formula") ?? string.Empty;
                        var description = query.GetString("Description") ?? string.Empty;
                        rawQueries.Add((name, formula, description));
                    }
                }
            }

            // Fast path: skip DataMashup XML, Connections, ListObjects, and Data Model when the workbook has zero
            // queries.
            if (rawQueries.Count == 0)
            {
                return new PowerQueryWorkbookReply(projectId, display, true, fastCombine, [], [], null);
            }

            var mashup = ReadDataMashupMetadata(book);
            var connectionMap = ReadPowerQueryConnections(book, rawQueries.Count);

            // Only touch Workbook.Model (which can cold-start Analysis Services) when a Mashup connection is actually
            // in the model.
            Dictionary<string, int>? modelCounts = null;

            foreach (var conn in connectionMap.Values)
            {
                if (conn.InModel)
                {
                    modelCounts = ReadModelTableCounts(book);
                    break;
                }
            }

            var items = new List<PowerQueryItemReply>(rawQueries.Count);

            foreach (var (name, formula, description) in rawQueries)
            {
                mashup.Entries.TryGetValue(name, out var entry);
                connectionMap.TryGetValue(name, out var connInfo);

                int? recordCount = null;

                if (connInfo?.InModel == true && modelCounts is not null)
                {
                    if (modelCounts.TryGetValue(name, out var rc))
                    {
                        recordCount = rc;
                    }

                    else if (
                        !string.IsNullOrWhiteSpace(connInfo.Name)
                        && modelCounts.TryGetValue($"conn:{connInfo.Name}", out rc)
                    )
                    {
                        recordCount = rc;
                    }
                }

                var connReply = connInfo is not null
                    ? connInfo with { RecordCount = recordCount }
                    : new PowerQueryConnectionReply(null, "connectionOnly", [], false, null, null, false, true);

                items.Add(
                    new PowerQueryItemReply(
                        name,
                        formula,
                        description,
                        entry?.GroupId,
                        entry?.Order,
                        entry?.IsParameterQuery ?? false,
                        entry?.ResultType,
                        connReply
                    )
                );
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

            return new PowerQueryWorkbookReply(projectId, display, true, fastCombine, groups, [.. items], null);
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

    private static Dictionary<string, PowerQueryConnectionReply> ReadPowerQueryConnections(
        DispatchObject book,
        int rawQueryCount
    )
    {
        var map = new Dictionary<string, PowerQueryConnectionReply>(StringComparer.OrdinalIgnoreCase);

        if (rawQueryCount <= 0)
        {
            return map;
        }

        var connNameToQuery = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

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
                var queryName = TryExtractQueryNameFromConnection(
                    conn,
                    connName,
                    out var refreshDate,
                    out var backgroundQuery,
                    readDetails: true
                );

                if (string.IsNullOrWhiteSpace(queryName))
                {
                    continue;
                }

                if (!string.IsNullOrWhiteSpace(connName))
                {
                    connNameToQuery[connName] = queryName;
                }

                _ = conn.TryGetBool("InModel", out var inModel);
                _ = conn.TryGetBool("RefreshWithRefreshAll", out var refreshAll);
                var ranges = ReadConnectionRanges(conn);

                if (map.TryGetValue(queryName, out var existing))
                {
                    var mergedRanges = existing.Ranges
                        .Concat(ranges)
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToArray();
                    var mergedModel = existing.InModel || inModel;
                    var mergedRefreshDate = PickLatestRefreshDate(existing.RefreshDate, refreshDate);
                    var mergedTarget = (mergedRanges.Length > 0, mergedModel) switch
                    {
                        (true, true) => "worksheetAndModel",
                        (true, false) => "worksheet",
                        (false, true) => "dataModel",
                        _ => "connectionOnly"
                    };
                    map[queryName] = existing with
                    {
                        LoadTarget = mergedTarget,
                        Ranges = mergedRanges,
                        InModel = mergedModel,
                        RefreshDate = mergedRefreshDate,
                        RefreshWithRefreshAll = existing.RefreshWithRefreshAll || refreshAll
                    };
                }

                else
                {
                    var loadTarget = (ranges.Length > 0, inModel) switch
                    {
                        (true, true) => "worksheetAndModel",
                        (true, false) => "worksheet",
                        (false, true) => "dataModel",
                        _ => "connectionOnly"
                    };

                    map[queryName] = new PowerQueryConnectionReply(
                        connName,
                        loadTarget,
                        ranges,
                        inModel,
                        null,
                        refreshDate,
                        refreshAll,
                        backgroundQuery
                    );
                }
            }

            if (count > 0)
            {
                MergeWorksheetListObjectRanges(book, map, connNameToQuery);
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"powerquery connections read skipped: {ex.Message}");
        }

        return map;
    }

    private static string? PickLatestRefreshDate(string? a, string? b)
    {
        if (string.IsNullOrWhiteSpace(a)) return b;

        if (string.IsNullOrWhiteSpace(b)) return a;

        return string.CompareOrdinal(a, b) >= 0 ? a : b;
    }

    private static string FormatExcelSheetRef(string? sheetName, string addr)
    {
        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return addr;
        }

        var needsQuotes = false;

        for (var i = 0; i < sheetName.Length; i++)
        {
            var ch = sheetName[i];

            if (!(char.IsLetterOrDigit(ch) || ch == '_'))
            {
                needsQuotes = true;
                break;
            }
        }

        if (!needsQuotes && char.IsDigit(sheetName[0]))
        {
            needsQuotes = true;
        }

        return needsQuotes
            ? $"'{sheetName.Replace("'", "''", StringComparison.Ordinal)}'!{addr}"
            : $"{sheetName}!{addr}";
    }

    private static void MergeWorksheetListObjectRanges(
        DispatchObject book,
        Dictionary<string, PowerQueryConnectionReply> map,
        Dictionary<string, string>? connNameToQuery = null
    )
    {
        try
        {
            using var sheets = book.GetObject("Worksheets");

            if (sheets is null)
            {
                return;
            }

            var sheetCount = sheets.GetInt32("Count");

            for (var s = 1; s <= sheetCount; s++)
            {
                using var sheet = sheets.GetItem(s);

                if (sheet is null)
                {
                    continue;
                }

                var sheetName = sheet.GetString("Name") ?? string.Empty;
                using var listObjects = sheet.GetObject("ListObjects");

                if (listObjects is null)
                {
                    continue;
                }

                var loCount = listObjects.GetInt32("Count");

                for (var i = 1; i <= loCount; i++)
                {
                    using var lo = listObjects.GetItem(i);

                    if (lo is null)
                    {
                        continue;
                    }

                    // xlSrcExternal (0) and xlSrcModel (3) carry a QueryTable; plain range tables (1) throw on
                    // .QueryTable.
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

                        var queryName = TryExtractQueryNameFromQueryTable(
                            qt,
                            out var connName,
                            out var refreshDate,
                            out var backgroundQuery,
                            readDetails: false,
                            connNameToQuery: connNameToQuery
                        );

                        if (string.IsNullOrWhiteSpace(queryName))
                        {
                            continue;
                        }

                        _ = qt.TryGetBool("BackgroundQuery", out backgroundQuery);
                        string? rangeText = null;

                        try
                        {
                            using var loRange = lo.GetObject("Range");
                            var addr = loRange?.GetString("Address");

                            if (!string.IsNullOrWhiteSpace(addr))
                            {
                                rangeText = FormatExcelSheetRef(sheetName, addr);
                            }
                        }

                        catch
                        {
                            // Keep going even if Range cannot be formatted.
                        }

                        if (map.TryGetValue(queryName, out var existing))
                        {
                            var mergedRanges = rangeText is not null
                                && !existing.Ranges.Contains(rangeText, StringComparer.OrdinalIgnoreCase)
                                ? [.. existing.Ranges, rangeText]
                                : existing.Ranges;
                            var target = existing.InModel ? "worksheetAndModel" : "worksheet";
                            map[queryName] = existing with
                            {
                                LoadTarget = target,
                                Ranges = mergedRanges,
                                RefreshDate = PickLatestRefreshDate(existing.RefreshDate, refreshDate)
                            };
                        }

                        else
                        {
                            map[queryName] = new PowerQueryConnectionReply(
                                connName ?? $"Query - {queryName}",
                                "worksheet",
                                rangeText is not null ? [rangeText] : [],
                                false,
                                null,
                                refreshDate,
                                true,
                                backgroundQuery
                            );
                        }
                    }

                    catch
                    {
                        // Skip unreadable external ListObjects cleanly.
                    }
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"powerquery listobject scan skipped: {ex.Message}");
        }
    }

    private static string? TryExtractQueryNameFromQueryTable(
        DispatchObject qt,
        out string? connName,
        out string? refreshDate,
        out bool backgroundQuery,
        bool readDetails = true,
        Dictionary<string, string>? connNameToQuery = null
    )
    {
        connName = null;
        refreshDate = null;
        backgroundQuery = true;

        try
        {
            using var wc = qt.GetObject("WorkbookConnection");

            if (wc is not null)
            {
                connName = wc.GetString("Name");

                if (
                    !readDetails
                    && connNameToQuery is not null
                        && !string.IsNullOrWhiteSpace(connName)
                        && connNameToQuery.TryGetValue(connName, out var cachedQuery)
                )
                {
                    return cachedQuery;
                }

                var fromWc = TryExtractQueryNameFromConnection(
                    wc,
                    connName ?? string.Empty,
                    out refreshDate,
                    out backgroundQuery,
                    readDetails
                );

                if (!string.IsNullOrWhiteSpace(fromWc))
                {
                    return fromWc;
                }
            }
        }

        catch
        {
            // Fall back to QueryTable.Connection directly.
        }

        try
        {
            var connText = qt.GetString("Connection") ?? string.Empty;

            if (PowerQueryConnectionString.IsMashupProvider(connText))
            {
                return PowerQueryConnectionString.ExtractProperty(connText, "Location");
            }
        }

        catch
        {
            // Not a Mashup QueryTable.
        }

        return null;
    }

    private static string? TryExtractQueryNameFromConnection(
        DispatchObject conn,
        string connName,
        out string? refreshDate,
        out bool backgroundQuery,
        bool readDetails = true
    )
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
                    // Check the provider string FIRST before touching RefreshDate (which throws COM 1004 on
                    // never-refreshed connections).
                    var connString = oledb.GetString("Connection") ?? string.Empty;

                    if (!PowerQueryConnectionString.IsMashupProvider(connString))
                    {
                        // Explicitly NOT a Mashup connection (e.g. SQL Server); never guess from connName.
                        return null;
                    }

                    if (readDetails)
                    {
                        try
                        {
                            _ = oledb.TryGetBool("BackgroundQuery", out backgroundQuery);
                        }

                        catch
                        {
                            // Leave default.
                        }

                        try
                        {
                            if (oledb.TryGetDateTime("RefreshDate", out var dt))
                            {
                                refreshDate = dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                            }
                        }

                        catch
                        {
                            // Never-refreshed connections throw COM 1004 on RefreshDate.
                        }
                    }

                    var location = PowerQueryConnectionString.ExtractProperty(connString, "Location");

                    if (!string.IsNullOrWhiteSpace(location))
                    {
                        return location;
                    }
                }
            }

            else if (connType != 0)
            {
                // Non-OLEDB connection types (ODBC, Text, Web, XML, Model) are not Mashup query connections.
                return null;
            }
        }

        catch
        {
            // Fall through to naming convention only if OLEDBConnection itself could not be inspected.
        }

        const string prefix = "Query - ";

        if (connName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) && connName.Length > prefix.Length)
        {
            var rest = connName[prefix.Length..].Trim();
            const string modelSuffix = " (Model)";

            if (rest.EndsWith(modelSuffix, StringComparison.OrdinalIgnoreCase) && rest.Length > modelSuffix.Length)
            {
                return rest[..^modelSuffix.Length].Trim();
            }

            return rest;
        }

        return null;
    }

    private static string? TryExtractQueryNameFromConnection(
        DispatchObject conn,
        out string? connName,
        out string? refreshDate,
        out bool backgroundQuery,
        bool readDetails = true
    )
    {
        connName = conn.GetString("Name") ?? string.Empty;
        return TryExtractQueryNameFromConnection(conn, connName, out refreshDate, out backgroundQuery, readDetails);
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
                    list.Add(FormatExcelSheetRef(sheetName, addr));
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

                if (table.TryGetInt32("RecordCount", out var rc))
                {
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        counts[name] = rc;
                    }

                    try
                    {
                        using var srcConn = table.GetObject("SourceWorkbookConnection");
                        var srcConnName = srcConn?.GetString("Name");

                        if (!string.IsNullOrWhiteSpace(srcConnName))
                        {
                            counts[$"conn:{srcConnName}"] = rc;
                        }
                    }

                    catch
                    {
                        // SourceWorkbookConnection may be absent for non-connection model tables.
                    }
                }
            }
        }

        catch
        {
            // Data Model may not be initialized in the workbook.
        }

        return counts;
    }

    private static DispatchObject? FindQueryByName(DispatchObject queries, string name) =>
        queries.FirstItemMatching(
            item => string.Equals(item.GetString("Name"), name, StringComparison.OrdinalIgnoreCase)
        );

    private static List<DispatchObject> FindAllMatchingConnections(DispatchObject book, string queryName)
    {
        var matches = new List<DispatchObject>();

        if (book.GetDispId("Connections") == DispId.Unknown)
        {
            return matches;
        }

        using var connections = book.GetObject("Connections");

        if (connections is null)
        {
            return matches;
        }

        var count = connections.GetInt32("Count");

        try
        {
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
                    var matched = TryExtractQueryNameFromConnection(conn, connName, out _, out _, readDetails: false);

                    if (string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase))
                    {
                        matches.Add(conn);
                        transferred = true;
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
        }

        catch
        {
            foreach (var m in matches)
            {
                m.Dispose();
            }

            throw;
        }

        return matches;
    }

    private static string BuildUniqueConnectionName(string canonicalName)
    {
        var tag = Guid
            .NewGuid()
            .ToString("N")[..8];
        var prefix = canonicalName.Length <= 44 ? canonicalName : canonicalName[..44];
        return $"Query - {prefix} ({tag})";
    }

    private static bool HasConnectionNamed(DispatchObject connections, string name)
    {
        var count = connections.GetInt32("Count");

        for (var i = 1; i <= count; i++)
        {
            using var conn = connections.GetItem(i);

            if (conn is null)
            {
                continue;
            }

            var connName = conn.GetString("Name") ?? string.Empty;

            if (string.Equals(connName, name, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static DispatchObject? FindExistingModelConnection(DispatchObject connections, string queryName) =>
        connections.FirstItemMatching(conn =>
        {
            var connName = conn.GetString("Name") ?? string.Empty;
            var matched = TryExtractQueryNameFromConnection(conn, connName, out _, out _, readDetails: false);

            if (!string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            var inModel = false;

            try
            {
                _ = conn.TryGetBool("InModel", out inModel);
            }

            catch { }

            return inModel;
        });

    private static void TryDeleteMatchingConnections(
        DispatchObject book,
        string queryName,
        string? excludeConnectionName = null,
        bool onlyInModel = false
    )
    {
        try
        {
            if (book.GetDispId("Connections") == DispId.Unknown)
            {
                return;
            }

            using var connections = book.GetObject("Connections");

            if (connections is null)
            {
                return;
            }

            var count = connections.GetInt32("Count");

            for (var i = count; i >= 1; i--)
            {
                using var conn = connections.GetItem(i);

                if (conn is null)
                {
                    continue;
                }

                var connName = conn.GetString("Name") ?? string.Empty;

                if (
                    !string.IsNullOrEmpty(excludeConnectionName)
                    && string.Equals(connName, excludeConnectionName, StringComparison.OrdinalIgnoreCase)
                )
                {
                    continue;
                }

                var matched = TryExtractQueryNameFromConnection(conn, connName, out _, out _, readDetails: false);

                if (!string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (onlyInModel)
                {
                    var inModel = false;

                    try
                    {
                        _ = conn.TryGetBool("InModel", out inModel);
                    }

                    catch { }

                    if (!inModel)
                    {
                        continue;
                    }
                }

                try
                {
                    conn.Invoke("Delete");
                }

                catch
                {
                    // Ignore connections locked by PivotTables or already removed.
                }
            }
        }

        catch
        {
            // Connections collection unavailable.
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
}
