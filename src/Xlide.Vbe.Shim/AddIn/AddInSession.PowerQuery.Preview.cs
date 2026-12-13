using System.Buffers;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;
using Xlide.Vbe.Core.PowerQuery;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.PowerQuery;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * POWER QUERY LIVE DATA PREVIEW (Excel):
 *
 * Tier 1 (Instant, read-only, zero workbook mutation):
 *   - Worksheet-loaded queries: reads bound ListObject HeaderRowRange + DataBodyRange via safe
 *     oleaut32 SAFEARRAY extraction.
 *   - Data Model-loaded queries: reads ModelTable schema/RecordCount and executes
 *     `EVALUATE TOPN(N, 'Table')` via ThisWorkbookDataModel.ModelConnection.ADOConnection.
 *
 * Tier 2 (On-demand live Mashup evaluation):
 *   - Evaluates connection-only queries, unsaved draft formulas, intermediate `let` steps, and
 *     nested table/record/list drill-down paths through Excel's real Mashup engine using a
 *     transient query + xlSheetVeryHidden worksheet, deterministic cleanup in `finally`, and
 *     preservation of ActiveSheet and Workbook.Saved.
 */
internal sealed partial class AddInSession
{
    private string HandlePowerQueryPreview(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body)
    {
        var sw = Stopwatch.StartNew();
        var payload = ParseWritePayload(args, body);
        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim();
        var stepName = string.IsNullOrWhiteSpace(payload.Step) ? null : payload.Step.Trim();
        var mode = (payload.Mode ?? "auto").Trim().ToLowerInvariant();
        if (mode is not ("auto" or "loaded" or "live"))
        {
            return SerializePreviewRefusal(
                projectArg,
                null,
                queryName,
                stepName,
                mode,
                sw.ElapsedMilliseconds,
                false,
                $"Unknown preview mode '{mode}'. Use auto, loaded, or live.");
        }

        var maxRows = Math.Clamp(
            payload.MaxRows ?? PowerQueryPreviewWrapper.DefaultMaxRows,
            PowerQueryPreviewWrapper.MinMaxRows,
            PowerQueryPreviewWrapper.MaxMaxRows);
        var maxCols = Math.Clamp(
            payload.MaxColumns ?? PowerQueryPreviewWrapper.DefaultMaxColumns,
            1,
            PowerQueryPreviewWrapper.MaxMaxColumns);
        var drillSteps = payload.DrillPath;
        var hasDrill = drillSteps is { Length: > 0 };

        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializePreviewRefusal(
                projectArg,
                null,
                queryName,
                stepName,
                mode,
                sw.ElapsedMilliseconds,
                !string.IsNullOrWhiteSpace(payload.Formula),
                "Workbook project was not found.");
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializePreviewRefusal(
                display,
                projectId,
                queryName,
                stepName,
                mode,
                sw.ElapsedMilliseconds,
                !string.IsNullOrWhiteSpace(payload.Formula),
                $"Workbook '{display}' could not be reached in Excel.");
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializePreviewRefusal(
                display,
                projectId,
                queryName,
                stepName,
                mode,
                sw.ElapsedMilliseconds,
                !string.IsNullOrWhiteSpace(payload.Formula),
                "This version of Excel does not expose Workbook.Queries.");
        }

        string? canonicalName = null;
        string? savedFormula = null;

        if (!string.IsNullOrWhiteSpace(queryName))
        {
            using var queries = book.GetObject("Queries");
            using var existing = queries is not null ? FindQueryByName(queries, queryName) : null;
            if (existing is not null)
            {
                canonicalName = existing.GetString("Name") ?? queryName;
                savedFormula = existing.GetString("Formula") ?? string.Empty;
            }
            else if (string.IsNullOrWhiteSpace(payload.Formula))
            {
                return SerializePreviewRefusal(
                    display,
                    projectId,
                    queryName,
                    stepName,
                    mode,
                    sw.ElapsedMilliseconds,
                    false,
                    $"Query '{queryName}' was not found in '{display}'.");
            }
        }

        var targetFormula = !string.IsNullOrWhiteSpace(payload.Formula)
            ? payload.Formula
            : savedFormula;

        var isDraft = !string.IsNullOrWhiteSpace(payload.Formula)
            && (savedFormula is null || !string.Equals(NormalizeLineEndings(payload.Formula), NormalizeLineEndings(savedFormula), StringComparison.Ordinal));

        if (string.IsNullOrWhiteSpace(targetFormula))
        {
            return SerializePreviewRefusal(
                display,
                projectId,
                canonicalName ?? queryName,
                stepName,
                mode,
                sw.ElapsedMilliseconds,
                isDraft,
                "Pass name=<query> or POST an M formula body to preview.");
        }

        // Tier 1: Instant read from already-loaded Worksheet ListObject or Data Model table
        // when previewing the saved final output (no draft diff, no intermediate step, no drillPath).
        var canUseLoaded = mode != "live"
            && !isDraft
            && stepName is null
            && !hasDrill
            && !string.IsNullOrWhiteSpace(canonicalName);

        if (canUseLoaded)
        {
            var worksheetReply = TryReadWorksheetPreview(book, display, projectId, canonicalName!, maxRows, maxCols, sw);
            if (worksheetReply is not null)
            {
                return JsonSerializer.Serialize(worksheetReply, PowerQueryJsonContext.Default.PowerQueryPreviewReply);
            }

            var modelReply = TryReadDataModelPreview(book, display, projectId, canonicalName!, maxRows, maxCols, sw);
            if (modelReply is not null)
            {
                return JsonSerializer.Serialize(modelReply, PowerQueryJsonContext.Default.PowerQueryPreviewReply);
            }

            if (mode == "loaded")
            {
                return SerializePreviewRefusal(
                    display,
                    projectId,
                    canonicalName,
                    null,
                    "loaded",
                    sw.ElapsedMilliseconds,
                    false,
                    $"Query '{canonicalName}' is connection-only (not loaded to a worksheet or Data Model). Run Live Eval to preview it.");
            }
        }
        else if (mode == "loaded")
        {
            var reason = isDraft
                ? "Loaded-only preview cannot evaluate unsaved draft formulas; switch to Live Eval."
                : stepName is not null
                    ? $"Loaded-only preview cannot isolate intermediate step '{stepName}'; switch to Live Eval."
                    : hasDrill
                        ? "Loaded-only preview cannot drill into nested M values; switch to Live Eval."
                        : "Loaded-only preview requires a saved workbook query name.";
            return SerializePreviewRefusal(
                display,
                projectId,
                canonicalName ?? queryName,
                stepName,
                "loaded",
                sw.ElapsedMilliseconds,
                isDraft,
                reason);
        }

        // Tier 2: On-demand live Mashup evaluation via transient query + xlSheetVeryHidden scratch sheet.
        return EvaluateLiveMashupPreview(
            book,
            display,
            projectId,
            canonicalName ?? queryName,
            targetFormula,
            stepName,
            maxRows,
            maxCols,
            drillSteps,
            isDraft,
            sw);
    }

    private static string NormalizeLineEndings(string text) =>
        text.Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\r", "\n", StringComparison.Ordinal);

    private static PowerQueryPreviewReply? TryReadWorksheetPreview(
        DispatchObject book,
        string display,
        string projectId,
        string queryName,
        int maxRows,
        int maxCols,
        Stopwatch sw)
    {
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

                    if (lo.TryGetInt32("SourceType", out var sourceType) && sourceType != 0 && sourceType != 3)
                    {
                        continue;
                    }

                    using var qt = lo.GetObject("QueryTable");
                    if (qt is null)
                    {
                        continue;
                    }

                    var matched = TryExtractQueryNameFromQueryTable(qt, out _, out _, out _);
                    if (!string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    string? sheetRange = null;
                    try
                    {
                        using var loRange = lo.GetObject("Range");
                        var addr = loRange?.GetString("Address");
                        if (!string.IsNullOrWhiteSpace(addr))
                        {
                            sheetRange = string.IsNullOrWhiteSpace(sheetName) ? addr : $"{sheetName}!{addr}";
                        }
                    }
                    catch
                    {
                        // Optional metadata.
                    }

                    var colNames = ReadListObjectHeaders(lo);
                    var totalCols = colNames.Length;
                    var visibleCols = Math.Min(totalCols, maxCols);
                    var truncatedCols = totalCols > visibleCols;

                    ComCellValue[][] matrix = [];
                    var totalRows = 0;
                    var truncated = false;

                    using (var dataBody = lo.GetObject("DataBodyRange"))
                    {
                        if (dataBody is not null && visibleCols > 0)
                        {
                            using var rowsObj = dataBody.GetObject("Rows");
                            totalRows = rowsObj?.GetInt32("Count") ?? 0;
                            if (totalRows > 0)
                            {
                                var takeRows = Math.Min(totalRows, maxRows);
                                truncated = totalRows > takeRows;
                                using var slice = dataBody.CallObject("Resize", takeRows, visibleCols);
                                if (slice is not null)
                                {
                                    // Read Range.Value (not Value2) so Excel VT_DATE and VT_CY remain typed.
                                    matrix = slice.ReadRangeMatrix("Value", takeRows, visibleCols);
                                }
                            }
                        }
                    }

                    var columns = BuildInferredColumns(colNames, matrix);
                    var rowsJson = SerializeMatrixToJsonElement(matrix);
                    return new PowerQueryPreviewReply(
                        Ok: true,
                        Project: display,
                        ProjectId: projectId,
                        QueryName: queryName,
                        Step: null,
                        Source: "worksheet",
                        Kind: "table",
                        ElapsedMs: sw.ElapsedMilliseconds,
                        Draft: false,
                        Truncated: truncated,
                        TotalRows: totalRows,
                        VisibleColumns: visibleCols,
                        TotalColumns: totalCols,
                        TruncatedColumns: truncatedCols,
                        SheetRange: sheetRange,
                        Columns: columns,
                        Rows: rowsJson,
                        Fields: null,
                        Items: null,
                        Value: null,
                        ValueTypeName: null,
                        FunctionInfo: null,
                        ByteLength: null,
                        EvaluationError: null,
                        Refusal: null);
                }
            }
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery worksheet preview '{queryName}' skipped: {ex.Message}");
        }

        return null;
    }

    private static string[] ReadListObjectHeaders(DispatchObject lo)
    {
        var names = new List<string>();
        try
        {
            using var listCols = lo.GetObject("ListColumns");
            if (listCols is not null)
            {
                var count = listCols.GetInt32("Count");
                for (var i = 1; i <= count; i++)
                {
                    using var col = listCols.GetItem(i);
                    names.Add(col?.GetString("Name") ?? $"Column{i}");
                }

                return [.. names];
            }
        }
        catch
        {
            // Fall back to HeaderRowRange.
        }

        try
        {
            using var headerRange = lo.GetObject("HeaderRowRange");
            if (headerRange is not null)
            {
                var row = headerRange.ReadRangeMatrix("Value2", 1, PowerQueryPreviewWrapper.MaxMaxColumns);
                if (row.Length > 0)
                {
                    for (var c = 0; c < row[0].Length; c++)
                    {
                        var cell = row[0][c];
                        names.Add(cell.Kind == ComCellKind.String && !string.IsNullOrEmpty(cell.Text)
                            ? cell.Text
                            : $"Column{c + 1}");
                    }
                }
            }
        }
        catch
        {
            // Ignore.
        }

        return [.. names];
    }

    private static PowerQueryPreviewReply? TryReadDataModelPreview(
        DispatchObject book,
        string display,
        string projectId,
        string queryName,
        int maxRows,
        int maxCols,
        Stopwatch sw)
    {
        try
        {
            // First check if a Mashup connection actually has InModel == true so we never cold-start Analysis Services unnecessarily.
            using var conn = FindMatchingConnection(book, queryName);
            if (conn is null || !conn.TryGetBool("InModel", out var inModel) || !inModel)
            {
                return null;
            }

            if (book.GetDispId("Model") == DispId.Unknown)
            {
                return null;
            }

            using var model = book.GetObject("Model");
            using var tables = model?.GetObject("ModelTables");
            if (tables is null)
            {
                return null;
            }

            string? matchedTableName = null;
            int? totalRows = null;
            var modelCols = new List<PowerQueryPreviewColumn>();

            var tCount = tables.GetInt32("Count");
            for (var i = 1; i <= tCount; i++)
            {
                using var tbl = tables.GetItem(i);
                var tName = tbl?.GetString("Name");
                if (tbl is null || string.IsNullOrWhiteSpace(tName))
                {
                    continue;
                }

                if (string.Equals(tName, queryName, StringComparison.OrdinalIgnoreCase))
                {
                    matchedTableName = tName;
                    if (tbl.TryGetInt32("RecordCount", out var rc))
                    {
                        totalRows = rc;
                    }

                    try
                    {
                        using var cols = tbl.GetObject("ModelTableColumns");
                        var cCount = cols?.GetInt32("Count") ?? 0;
                        for (var c = 1; c <= cCount; c++)
                        {
                            using var col = cols!.GetItem(c);
                            var cName = col?.GetString("Name");
                            if (string.IsNullOrWhiteSpace(cName))
                            {
                                continue;
                            }

                            var (typeName, kind) = MapModelDataType(col!);
                            modelCols.Add(new PowerQueryPreviewColumn(cName, typeName, kind, true));
                        }
                    }
                    catch
                    {
                        // Column metadata fallback happens from Recordset Fields.
                    }

                    break;
                }
            }

            if (matchedTableName is null)
            {
                return null;
            }

            using var connections = book.GetObject("Connections");
            if (connections is null)
            {
                return null;
            }

            using var dmConn = FindDataModelConnection(connections);
            if (dmConn is null)
            {
                return null;
            }

            using var modelConn = dmConn.GetObject("ModelConnection");
            using var adoConn = modelConn?.GetObject("ADOConnection");
            if (adoConn is null)
            {
                return null;
            }

            var escapedTable = matchedTableName.Replace("'", "''", StringComparison.Ordinal);
            var dax = $"EVALUATE TOPN({maxRows.ToString(CultureInfo.InvariantCulture)}, '{escapedTable}')";
            using var rs = adoConn.CallObject("Execute", dax);
            if (rs is null)
            {
                return null;
            }

            try
            {
                using var fields = rs.GetObject("Fields");
                var fieldCount = fields?.GetInt32("Count") ?? 0;
                var visibleCols = Math.Min(fieldCount, maxCols);
                var fieldNames = new string[fieldCount];

                for (var c = 0; c < fieldCount; c++)
                {
                    using var f = fields!.GetItem(c);
                    var rawField = f?.GetString("Name") ?? $"Column{c + 1}";
                    fieldNames[c] = StripDaxFieldPrefix(rawField);
                }

                var rows = new List<ComCellValue[]>();
                while (rows.Count < maxRows && (!rs.TryGetBool("EOF", out var eof) || !eof))
                {
                    var row = new ComCellValue[visibleCols];
                    for (var c = 0; c < visibleCols; c++)
                    {
                        using var f = fields!.GetItem(c);
                        row[c] = f is not null ? f.ReadVariantCell("Value") : ComCellValue.Null;
                    }

                    rows.Add(row);
                    rs.Invoke("MoveNext");
                }

                var matrix = rows.ToArray();
                var columns = modelCols.Count >= fieldCount
                    ? modelCols.ToArray()
                    : BuildInferredColumns(fieldNames, matrix);
                var totalCols = Math.Max(fieldCount, columns.Length);
                var truncated = totalRows is int tr ? tr > rows.Count : rows.Count >= maxRows;

                return new PowerQueryPreviewReply(
                    Ok: true,
                    Project: display,
                    ProjectId: projectId,
                    QueryName: queryName,
                    Step: null,
                    Source: "dataModel",
                    Kind: "table",
                    ElapsedMs: sw.ElapsedMilliseconds,
                    Draft: false,
                    Truncated: truncated,
                    TotalRows: totalRows,
                    VisibleColumns: visibleCols,
                    TotalColumns: totalCols,
                    TruncatedColumns: totalCols > visibleCols,
                    SheetRange: null,
                    Columns: columns,
                    Rows: SerializeMatrixToJsonElement(matrix),
                    Fields: null,
                    Items: null,
                    Value: null,
                    ValueTypeName: null,
                    FunctionInfo: null,
                    ByteLength: null,
                    EvaluationError: null,
                    Refusal: null);
            }
            finally
            {
                try
                {
                    rs.Invoke("Close");
                }
                catch
                {
                    // Recordset may already be closed.
                }
            }
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery dataModel preview '{queryName}' skipped: {ex.Message}");
            return null;
        }
    }

    private static DispatchObject? FindDataModelConnection(DispatchObject connections)
    {
        try
        {
            var direct = connections.GetItem("ThisWorkbookDataModel");
            if (direct is not null)
            {
                return direct;
            }
        }
        catch
        {
            // Fall through to scan by Type == 7 (xlConnectionTypeMODEL).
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
                if (conn.TryGetInt32("Type", out var t) && t == 7)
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

    private static string StripDaxFieldPrefix(string fieldName)
    {
        var open = fieldName.IndexOf('[');
        var close = fieldName.LastIndexOf(']');
        if (open >= 0 && close > open)
        {
            return fieldName[(open + 1)..close];
        }

        return fieldName;
    }

    private static (string TypeName, string Kind) MapModelDataType(DispatchObject col)
    {
        if (!col.TryGetInt32("DataType", out var dt))
        {
            return ("Any.Type", "any");
        }

        // ADODB DataTypeEnum codes used by Excel ModelTableColumn.DataType
        return dt switch
        {
            2 or 3 or 16 or 17 or 18 or 19 or 20 or 21 => ("Int64.Type", "number"),
            4 or 5 or 14 or 131 => ("Number.Type", "number"),
            6 => ("Currency.Type", "number"),
            7 or 133 or 135 => ("DateTime.Type", "datetime"),
            11 => ("Logical.Type", "logical"),
            8 or 129 or 130 or 200 or 202 or 203 => ("Text.Type", "text"),
            _ => ("Any.Type", "any"),
        };
    }

    private string EvaluateLiveMashupPreview(
        DispatchObject book,
        string display,
        string projectId,
        string? queryName,
        string formula,
        string? stepName,
        int maxRows,
        int maxCols,
        PowerQueryDrillStepInput[]? drillSteps,
        bool isDraft,
        Stopwatch sw)
    {
        if (book.TryGetBool("ProtectStructure", out var protectedStruct) && protectedStruct)
        {
            return SerializePreviewRefusal(
                display,
                projectId,
                queryName,
                stepName,
                "mashup",
                sw.ElapsedMilliseconds,
                isDraft,
                "Workbook structure is protected; live Mashup preview requires adding a temporary hidden worksheet. Load the query to a worksheet or Data Model for read-only preview, or unprotect workbook structure.");
        }

        List<PreviewDrillStep>? coreDrill = null;
        if (drillSteps is { Length: > 0 })
        {
            coreDrill = new List<PreviewDrillStep>(drillSteps.Length);
            foreach (var d in drillSteps)
            {
                coreDrill.Add(new PreviewDrillStep(d.Kind, d.Row, d.Column, d.Field, d.Index));
            }
        }

        if (!PowerQueryPreviewWrapper.TryBuildWrappedFormula(
                formula,
                stepName,
                maxRows,
                maxCols,
                coreDrill,
                out var wrappedM,
                out var wrapError))
        {
            return SerializePreviewRefusal(
                display,
                projectId,
                queryName,
                stepName,
                "mashup",
                sw.ElapsedMilliseconds,
                isDraft,
                wrapError ?? "Could not build live preview wrapper.");
        }

        var tempName = $"__xlide_prev_{Guid.NewGuid():N}"[..22];
        var wasSaved = false;
        _ = book.TryGetBool("Saved", out wasSaved);

        var prevScreenUpdating = true;
        var prevDisplayAlerts = true;
        var prevEnableEvents = true;
        var changedScreen = false;
        var changedAlerts = false;
        var changedEvents = false;

        DispatchObject? prevActiveSheet = null;
        DispatchObject? tempQuery = null;
        DispatchObject? tempSheet = null;
        DispatchObject? tempListObj = null;

        try
        {
            try
            {
                prevActiveSheet = book.GetObject("ActiveSheet");
            }
            catch
            {
                // Workbook may have no active sheet.
            }

            if (_hostApp is not null)
            {
                if (_hostApp.TryGetBool("ScreenUpdating", out prevScreenUpdating) && prevScreenUpdating)
                {
                    _hostApp.SetBool("ScreenUpdating", false);
                    changedScreen = true;
                }

                if (_hostApp.TryGetBool("DisplayAlerts", out prevDisplayAlerts) && prevDisplayAlerts)
                {
                    _hostApp.SetBool("DisplayAlerts", false);
                    changedAlerts = true;
                }

                if (_hostApp.TryGetBool("EnableEvents", out prevEnableEvents) && prevEnableEvents)
                {
                    _hostApp.SetBool("EnableEvents", false);
                    changedEvents = true;
                }
            }

            using var queries = book.GetObject("Queries");
            if (queries is null)
            {
                return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "Workbook.Queries returned null.");
            }

            tempQuery = queries.CallObject("Add", tempName, wrappedM);
            if (tempQuery is null)
            {
                return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "Failed to create temporary preview query.");
            }

            using var sheets = book.GetObject("Worksheets");
            if (sheets is null)
            {
                return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "Workbook.Worksheets returned null.");
            }

            tempSheet = sheets.CallObject("Add");
            if (tempSheet is null)
            {
                return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "Failed to create temporary hidden worksheet.");
            }

            try
            {
                // xlSheetVeryHidden == 2
                tempSheet.SetInt32("Visible", 2);
            }
            catch
            {
                // ScreenUpdating is false; still safe if Visible cannot be set.
            }

            using var destRange = tempSheet.CallObject("Range", "A1");
            using var listObjects = tempSheet.GetObject("ListObjects");
            if (destRange is null || listObjects is null)
            {
                return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "Could not bind preview table on temporary worksheet.");
            }

            var connStr = PowerQueryConnectionString.BuildMashupConnectionString(tempName);
            var cmdSql = PowerQueryConnectionString.BuildSelectCommandText(tempName);
            tempListObj = listObjects.CallAddExternalListObject(0, connStr, 1, destRange);
            if (tempListObj is null)
            {
                return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "ListObjects.Add returned null during live preview.");
            }

            using (var qt = tempListObj.GetObject("QueryTable"))
            {
                if (qt is null)
                {
                    return SerializePreviewRefusal(display, projectId, queryName, stepName, "mashup", sw.ElapsedMilliseconds, isDraft, "Preview QueryTable was null.");
                }

                qt.SetInt32("CommandType", 2); // xlCmdSql
                qt.SetString("CommandText", cmdSql);
                qt.SetBool("BackgroundQuery", false);
                qt.Invoke("Refresh", false);
            }

            var chunkBuilder = new StringBuilder(4096);
            using (var dataBody = tempListObj.GetObject("DataBodyRange"))
            {
                if (dataBody is not null)
                {
                    var chunks = dataBody.ReadRangeMatrix("Value2", 4096, 1);
                    for (var r = 0; r < chunks.Length; r++)
                    {
                        if (chunks[r].Length > 0 && chunks[r][0].Kind == ComCellKind.String && chunks[r][0].Text is { } part)
                        {
                            chunkBuilder.Append(part);
                        }
                    }
                }
            }

            var rawJson = chunkBuilder.ToString();
            if (string.IsNullOrWhiteSpace(rawJson))
            {
                return SerializePreviewRefusal(
                    display,
                    projectId,
                    queryName,
                    stepName,
                    "mashup",
                    sw.ElapsedMilliseconds,
                    isDraft,
                    "Live Mashup preview returned an empty payload.");
            }

            return ParseMashupEnvelopeToReply(
                rawJson,
                display,
                projectId,
                queryName,
                stepName,
                isDraft,
                sw.ElapsedMilliseconds);
        }
        catch (Exception ex)
        {
            // Syntax errors or Mashup evaluation failures surface cleanly as structured error previews.
            Log.Verbose($"powerquery live preview '{queryName ?? "(draft)"}' error: {ex.Message}");
            var reply = new PowerQueryPreviewReply(
                Ok: true,
                Project: display,
                ProjectId: projectId,
                QueryName: queryName,
                Step: stepName,
                Source: "mashup",
                Kind: "error",
                ElapsedMs: sw.ElapsedMilliseconds,
                Draft: isDraft,
                Truncated: false,
                TotalRows: null,
                VisibleColumns: null,
                TotalColumns: null,
                TruncatedColumns: null,
                SheetRange: null,
                Columns: null,
                Rows: null,
                Fields: null,
                Items: null,
                Value: null,
                ValueTypeName: null,
                FunctionInfo: null,
                ByteLength: null,
                EvaluationError: new PowerQueryPreviewError("EvaluationError", ex.Message, null),
                Refusal: null);
            return JsonSerializer.Serialize(reply, PowerQueryJsonContext.Default.PowerQueryPreviewReply);
        }
        finally
        {
            if (tempListObj is not null)
            {
                try
                {
                    tempListObj.Invoke("Delete");
                }
                catch
                {
                    // Best-effort cleanup.
                }

                tempListObj.Dispose();
            }

            TryDeleteMatchingConnections(book, tempName);

            if (tempQuery is not null)
            {
                try
                {
                    tempQuery.Invoke("Delete");
                }
                catch
                {
                    // Best-effort cleanup.
                }

                tempQuery.Dispose();
            }

            if (tempSheet is not null)
            {
                try
                {
                    try
                    {
                        tempSheet.Invoke("Delete");
                    }
                    catch
                    {
                        tempSheet.SetInt32("Visible", -1);
                        tempSheet.Invoke("Delete");
                    }
                }
                catch
                {
                    // Best-effort cleanup.
                }

                tempSheet.Dispose();
            }

            if (prevActiveSheet is not null)
            {
                try
                {
                    prevActiveSheet.Invoke("Activate");
                }
                catch
                {
                    // Previous active sheet may no longer be activatable.
                }

                prevActiveSheet.Dispose();
            }

            if (_hostApp is not null)
            {
                if (changedEvents)
                {
                    try { _hostApp.SetBool("EnableEvents", prevEnableEvents); } catch { }
                }

                if (changedAlerts)
                {
                    try { _hostApp.SetBool("DisplayAlerts", prevDisplayAlerts); } catch { }
                }

                if (changedScreen)
                {
                    try { _hostApp.SetBool("ScreenUpdating", prevScreenUpdating); } catch { }
                }
            }

            if (wasSaved)
            {
                try
                {
                    book.SetBool("Saved", true);
                }
                catch
                {
                    // Ignore if workbook cannot restore Saved flag.
                }
            }
        }
    }

    private static string ParseMashupEnvelopeToReply(
        string rawJson,
        string display,
        string projectId,
        string? queryName,
        string? stepName,
        bool isDraft,
        long elapsedMs)
    {
        try
        {
            using var doc = JsonDocument.Parse(rawJson);
            var root = doc.RootElement;
            var kind = root.TryGetProperty("kind", out var kEl) && kEl.ValueKind == JsonValueKind.String
                ? kEl.GetString() ?? "scalar"
                : "scalar";

            var truncated = root.TryGetProperty("truncated", out var trEl) && trEl.ValueKind == JsonValueKind.True;
            int? totalRows = root.TryGetProperty("totalRows", out var totREl) && totREl.TryGetInt32(out var trVal) ? trVal : null;
            int? visibleCols = root.TryGetProperty("visibleColumns", out var visEl) && visEl.TryGetInt32(out var vcVal) ? vcVal : null;
            int? totalCols = root.TryGetProperty("totalColumns", out var totCEl) && totCEl.TryGetInt32(out var tcVal) ? tcVal : null;
            bool? truncatedCols = root.TryGetProperty("truncatedColumns", out var trCEl) && trCEl.ValueKind is JsonValueKind.True or JsonValueKind.False
                ? trCEl.GetBoolean()
                : null;

            PowerQueryPreviewColumn[]? columns = null;
            if (root.TryGetProperty("columns", out var colsEl) && colsEl.ValueKind == JsonValueKind.Array)
            {
                var colList = new List<PowerQueryPreviewColumn>();
                foreach (var c in colsEl.EnumerateArray())
                {
                    var name = c.TryGetProperty("name", out var n) ? n.GetString() ?? string.Empty : string.Empty;
                    var typeName = c.TryGetProperty("typeName", out var tn) ? tn.GetString() ?? "Any.Type" : "Any.Type";
                    var cKind = c.TryGetProperty("kind", out var ck) ? ck.GetString() ?? "any" : "any";
                    var nullable = !c.TryGetProperty("nullable", out var nb) || nb.ValueKind != JsonValueKind.False;
                    colList.Add(new PowerQueryPreviewColumn(name, typeName, cKind, nullable));
                }

                columns = [.. colList];
            }

            JsonElement? rows = root.TryGetProperty("rows", out var rowsEl) ? rowsEl.Clone() : null;
            JsonElement? fields = root.TryGetProperty("fields", out var fieldsEl) ? fieldsEl.Clone() : null;
            JsonElement? items = root.TryGetProperty("items", out var itemsEl) ? itemsEl.Clone() : null;
            JsonElement? scalarVal = root.TryGetProperty("value", out var valEl) ? valEl.Clone() : null;
            string? valTypeName = root.TryGetProperty("typeName", out var vtEl) && vtEl.ValueKind == JsonValueKind.String
                ? vtEl.GetString()
                : null;
            long? byteLength = root.TryGetProperty("byteLength", out var blEl) && blEl.TryGetInt64(out var blVal) ? blVal : null;

            JsonElement? fnInfo = null;
            if (kind == "function")
            {
                fnInfo = root.Clone();
            }

            PowerQueryPreviewError? err = null;
            if (root.TryGetProperty("error", out var errEl) && errEl.ValueKind == JsonValueKind.Object)
            {
                var reason = errEl.TryGetProperty("reason", out var r) ? r.GetString() ?? "Error" : "Error";
                var msg = errEl.TryGetProperty("message", out var m) ? m.GetString() ?? "Evaluation error" : "Evaluation error";
                var detail = errEl.TryGetProperty("detail", out var d) && d.ValueKind == JsonValueKind.String ? d.GetString() : null;
                err = new PowerQueryPreviewError(reason, msg, detail);
            }

            var reply = new PowerQueryPreviewReply(
                Ok: true,
                Project: display,
                ProjectId: projectId,
                QueryName: queryName,
                Step: stepName,
                Source: "mashup",
                Kind: kind,
                ElapsedMs: elapsedMs,
                Draft: isDraft,
                Truncated: truncated,
                TotalRows: totalRows,
                VisibleColumns: visibleCols,
                TotalColumns: totalCols,
                TruncatedColumns: truncatedCols,
                SheetRange: null,
                Columns: columns,
                Rows: rows,
                Fields: fields,
                Items: items,
                Value: scalarVal,
                ValueTypeName: valTypeName,
                FunctionInfo: fnInfo,
                ByteLength: byteLength,
                EvaluationError: err,
                Refusal: null);
            return JsonSerializer.Serialize(reply, PowerQueryJsonContext.Default.PowerQueryPreviewReply);
        }
        catch (Exception ex)
        {
            return SerializePreviewRefusal(
                display,
                projectId,
                queryName,
                stepName,
                "mashup",
                elapsedMs,
                isDraft,
                $"Could not parse Mashup preview payload: {ex.Message}");
        }
    }

    private static PowerQueryPreviewColumn[] BuildInferredColumns(string[] names, ComCellValue[][] matrix)
    {
        var cols = new PowerQueryPreviewColumn[names.Length];
        for (var c = 0; c < names.Length; c++)
        {
            ComCellKind? seen = null;
            var mixed = false;
            var hasNull = false;
            for (var r = 0; r < matrix.Length; r++)
            {
                if (c >= matrix[r].Length)
                {
                    hasNull = true;
                    continue;
                }

                var k = matrix[r][c].Kind;
                if (k == ComCellKind.Null)
                {
                    hasNull = true;
                    continue;
                }

                if (k == ComCellKind.Error)
                {
                    continue;
                }

                if (seen is null)
                {
                    seen = k;
                }
                else if (seen != k)
                {
                    mixed = true;
                    break;
                }
            }

            var (typeName, kind) = mixed || seen is null
                ? ("Any.Type", "any")
                : seen.Value switch
                {
                    ComCellKind.Number or ComCellKind.SpecialNumber => ("Number.Type", "number"),
                    ComCellKind.String => ("Text.Type", "text"),
                    ComCellKind.Boolean => ("Logical.Type", "logical"),
                    ComCellKind.Date => ("Date.Type", "date"),
                    ComCellKind.DateTime => ("DateTime.Type", "datetime"),
                    _ => ("Any.Type", "any"),
                };
            cols[c] = new PowerQueryPreviewColumn(names[c], typeName, kind, hasNull);
        }

        return cols;
    }

    private static JsonElement SerializeMatrixToJsonElement(ComCellValue[][] matrix)
    {
        var buffer = new ArrayBufferWriter<byte>(Math.Max(256, matrix.Length * 64));
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartArray();
            foreach (var row in matrix)
            {
                writer.WriteStartArray();
                foreach (var cell in row)
                {
                    WriteCellJson(writer, cell);
                }

                writer.WriteEndArray();
            }

            writer.WriteEndArray();
        }

        using var doc = JsonDocument.Parse(buffer.WrittenMemory);
        return doc.RootElement.Clone();
    }

    private static void WriteCellJson(Utf8JsonWriter writer, ComCellValue cell)
    {
        switch (cell.Kind)
        {
            case ComCellKind.Null:
                writer.WriteNullValue();
                break;
            case ComCellKind.String:
                writer.WriteStringValue(cell.Text ?? string.Empty);
                break;
            case ComCellKind.Number:
                writer.WriteNumberValue(cell.Number);
                break;
            case ComCellKind.Boolean:
                writer.WriteBooleanValue(cell.Bool);
                break;
            case ComCellKind.SpecialNumber:
                writer.WriteStartObject();
                writer.WriteString("__xlide", "specialNumber");
                writer.WriteString("text", cell.Text ?? "NaN");
                writer.WriteEndObject();
                break;
            case ComCellKind.Date:
                writer.WriteStartObject();
                writer.WriteString("__xlide", "date");
                writer.WriteString("text", cell.Text ?? string.Empty);
                writer.WriteEndObject();
                break;
            case ComCellKind.DateTime:
                writer.WriteStartObject();
                writer.WriteString("__xlide", "datetime");
                writer.WriteString("text", cell.Text ?? string.Empty);
                writer.WriteEndObject();
                break;
            case ComCellKind.Error:
                writer.WriteStartObject();
                writer.WriteString("__xlide", "error");
                writer.WriteString("reason", "ExcelError");
                writer.WriteString("message", cell.Text ?? "#VALUE!");
                writer.WriteEndObject();
                break;
            default:
                writer.WriteNullValue();
                break;
        }
    }

    private static string SerializePreviewRefusal(
        string? project,
        string? projectId,
        string? queryName,
        string? step,
        string source,
        long elapsedMs,
        bool isDraft,
        string refusal) =>
        JsonSerializer.Serialize(
            new PowerQueryPreviewReply(
                Ok: false,
                Project: project,
                ProjectId: projectId,
                QueryName: queryName,
                Step: step,
                Source: source,
                Kind: "none",
                ElapsedMs: elapsedMs,
                Draft: isDraft,
                Truncated: false,
                TotalRows: null,
                VisibleColumns: null,
                TotalColumns: null,
                TruncatedColumns: null,
                SheetRange: null,
                Columns: null,
                Rows: null,
                Fields: null,
                Items: null,
                Value: null,
                ValueTypeName: null,
                FunctionInfo: null,
                ByteLength: null,
                EvaluationError: null,
                Refusal: refusal),
            PowerQueryJsonContext.Default.PowerQueryPreviewReply);
}
