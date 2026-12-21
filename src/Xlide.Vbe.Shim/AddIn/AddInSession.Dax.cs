using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using Xlide.Vbe.Core.Dax;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Dax;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.PowerQuery;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * DAX: a workbook's Data Model - its tables, columns and measures - and queries run against it,
 * what DAX Studio does for Power Pivot, for the workbooks open in Excel.
 *
 * Everything goes through Excel's own object model, in Excel's process:
 *
 *   - the model's shape from Workbook.Model (ModelTables, ModelMeasures, ModelRelationships);
 *   - a measure written through ModelMeasure.Formula, or ModelMeasures.Add, where Excel checks
 *     the syntax and says what is wrong, with a place;
 *   - a query run through the model's own ADO connection
 *     (Model.DataModelConnection.ModelConnection.ADOConnection) - the embedded engine takes no
 *     connection of anyone else's;
 *   - the engine's DAX functions from its MDSCHEMA_FUNCTIONS rowset, parameters and all.
 *
 * What Excel does not say: why a query was refused (ADO gets a code and no text, which
 * DaxEngine and the engine's resource file turn back into its message), and that a measure names
 * a column that is not there (Excel takes the formula; the page checks names against the model).
 *
 * A measure's tab is an item tab with the "dax" face named [Measure]; a query's is the same face
 * named without brackets (Query 1), whose text the page keeps. Requests come over the names
 * channel with a "dax." prefix.
 */
internal sealed partial class AddInSession
{
    private const string DaxActionPrefix = "dax.";

    /// <summary>The face a measure's or a DAX query's tab wears.</summary>
    private const string DaxFace = "dax";

    /// <summary>The most rows a query sends to the page, whatever it asks for.</summary>
    private const int MostDaxRows = 100_000;

    /// <summary>MDSCHEMA_FUNCTIONS' ORIGIN for DAX's own functions (1 is MDX).</summary>
    private const int DaxOriginTable = 3;
    private const int DaxOriginScalar = 4;

    /// <summary>The engine's DAX functions, read once: they are the engine's and do not change.</summary>
    private DaxFunctionReply[]? _daxFunctions;

    /// <summary>A measure's tab name: [Total Sales]. A query's has no brackets, and a measure's name cannot hold one.</summary>
    private static bool IsMeasureTab(string? name) =>
        name is { Length: > 2 } && name[0] == '[' && name[^1] == ']';

    private static string MeasureTabName(string measure) => $"[{measure}]";

    private string HandleDaxOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var project);
        args.TryGetValue("name", out var name);

        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return action.ToLowerInvariant() switch
            {
                "list" => JsonSerializer.Serialize(new DaxListReply(true, HostApp.Name, [], null), DaxJsonContext.Default.DaxListReply),
                "functions" => JsonSerializer.Serialize(new DaxFunctionsReply(false, [], "DAX belongs to Excel's Data Model."), DaxJsonContext.Default.DaxFunctionsReply),
                _ => DaxMutation(false, action, project, name, null, "DAX belongs to Excel's Data Model.", null),
            };
        }

        switch (action.ToLowerInvariant())
        {
            case "list":
                return JsonSerializer.Serialize(GatherDax(), DaxJsonContext.Default.DaxListReply);
            case "open":
                return OpenDaxTab(project, name, args.TryGetValue("allowNew", out var allow) && allow == "1");
            case "close":
                var closed = !string.IsNullOrWhiteSpace(name) && CloseNameTab(name, project, DaxFace);
                return DaxMutation(true, "close", project, name, closed ? "closed" : null, null, null);
            case "apply":
                return ApplyDax(project, body);
            case "format":
                return FormatMeasure(project, body);
            case "query":
                return RunDaxQuery(project, body);
            case "functions":
                return JsonSerializer.Serialize(DaxFunctions(project), DaxJsonContext.Default.DaxFunctionsReply);
            default:
                return DaxMutation(false, action, project, name, null, $"Unknown DAX action '{action}'.", null);
        }
    }

    private DaxListReply GatherDax()
    {
        var results = new List<DaxWorkbookReply>();
        var openBooks = SnapshotOpenWorkbooks();
        try
        {
            foreach (var projectId in GetOrderedPowerQueryProjectIds(null))
            {
                var display = DisplayFromProjectId(projectId);
                if (string.IsNullOrWhiteSpace(display) || IsProjectIgnored(projectId, display))
                {
                    continue;
                }

                if (openBooks.TryGetValue(display, out var book))
                {
                    results.Add(ReadDataModel(book, projectId, display));
                    continue;
                }

                using var addIn = FindWorkbookWithRetry(display);
                if (addIn is not null)
                {
                    results.Add(ReadDataModel(addIn, projectId, display));
                }
            }
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new DaxListReply(true, HostApp.Name, [.. results], null);
    }

    /// <summary>
    /// A workbook's Data Model: its tables and their columns, its measures, its relationships.
    /// A workbook whose model is empty has no ThisWorkbookDataModel connection, and is not asked
    /// for more: reading Model.ModelTables would start the engine for nothing.
    /// </summary>
    private static DaxWorkbookReply ReadDataModel(DispatchObject book, string projectId, string display)
    {
        try
        {
            if (book.GetDispId("Model") == DispId.Unknown)
            {
                return new DaxWorkbookReply(projectId, display, false, [], [], [], "This Excel has no Data Model.");
            }

            using (var connections = book.GetObject("Connections"))
            {
                using var modelConnection = connections is null ? null : FindDataModelConnection(connections);
                if (modelConnection is null)
                {
                    return new DaxWorkbookReply(projectId, display, false, [], [], [], null);
                }
            }

            using var model = book.GetObject("Model");
            if (model is null)
            {
                return new DaxWorkbookReply(projectId, display, false, [], [], [], null);
            }

            return new DaxWorkbookReply(projectId, display, true, ReadModelTables(model), ReadMeasures(model), ReadRelationships(model), null);
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            Log.Info($"dax: the Data Model of {display} could not be read: {ex.Message}");
            return new DaxWorkbookReply(projectId, display, false, [], [], [], $"The Data Model of {display} could not be read: {ex.Message}");
        }
    }

    private static DaxTableReply[] ReadModelTables(DispatchObject model)
    {
        using var tables = model.GetObject("ModelTables");
        var count = tables?.GetInt32("Count") ?? 0;
        var result = new List<DaxTableReply>(count);
        for (var i = 1; i <= count; i++)
        {
            using var table = tables!.GetItem(i);
            if (table?.GetString("Name") is not { } name)
            {
                continue;
            }

            long? rows = null;
            try
            {
                var cell = table.ReadVariantCell("RecordCount");
                rows = cell.Kind switch
                {
                    ComCellKind.Int64 => cell.Int64,
                    ComCellKind.Number => (long)cell.Number,
                    _ => null,
                };
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                // A table not loaded yet has no count to give.
            }

            var columns = new List<DaxColumnReply>();
            using (var cols = table.GetObject("ModelTableColumns"))
            {
                var columnCount = cols?.GetInt32("Count") ?? 0;
                for (var c = 1; c <= columnCount; c++)
                {
                    using var column = cols!.GetItem(c);
                    if (column?.GetString("Name") is { } columnName)
                    {
                        var type = column.TryGetInt32("DataType", out var ado) ? DaxEngine.ColumnTypeOf(ado) : "Unknown";
                        columns.Add(new DaxColumnReply(columnName, type));
                    }
                }
            }

            result.Add(new DaxTableReply(name, rows, [.. columns]));
        }

        return [.. result];
    }

    private static DaxMeasureReply[] ReadMeasures(DispatchObject model)
    {
        using var measures = model.GetObject("ModelMeasures");
        var count = measures?.GetInt32("Count") ?? 0;
        var result = new List<DaxMeasureReply>(count);
        for (var i = 1; i <= count; i++)
        {
            using var measure = measures!.GetItem(i);
            if (measure is not null && ReadMeasure(measure) is { } one)
            {
                result.Add(one);
            }
        }

        return [.. result];
    }

    private static DaxMeasureReply? ReadMeasure(DispatchObject measure)
    {
        if (measure.GetString("Name") is not { } name)
        {
            return null;
        }

        var formula = measure.GetString("Formula") ?? string.Empty;
        var description = measure.TryGetString("Description", out var said) && !string.IsNullOrEmpty(said) ? said : null;
        string table;
        using (var associated = measure.GetObject("AssociatedTable"))
        {
            table = associated?.GetString("Name") ?? string.Empty;
        }

        var (format, kind, decimals, thousands) = DescribeFormat(measure);
        return new DaxMeasureReply(MeasureTabName(name), name, table, formula, description, format, kind, decimals, thousands, HashOf(formula));
    }

    /// <summary>How a measure's values are shown, from the kind of FormatInformation object Excel keeps.</summary>
    private static (string? Label, string? Kind, int? Decimals, bool? Thousands) DescribeFormat(DispatchObject measure)
    {
        try
        {
            using var format = measure.GetObject("FormatInformation");
            var type = format?.TypeName();
            if (format is null || type is null)
            {
                return (null, null, null, null);
            }

            int? decimals = format.TryGetInt32("DecimalPlaces", out var places) ? places : null;
            bool? thousands = format.TryGetBool("UseThousandSeparator", out var separator) ? separator : null;
            var placesText = decimals is { } n ? $", {n} decimal place{(n == 1 ? string.Empty : "s")}" : string.Empty;
            return type switch
            {
                "ModelFormatGeneral" => ("General", "general", null, null),
                "ModelFormatDecimalNumber" => ($"Decimal Number{placesText}", "decimal", decimals, thousands),
                "ModelFormatWholeNumber" => ("Whole Number", "whole", null, thousands),
                "ModelFormatPercentageNumber" => ($"Percentage{placesText}", "percentage", decimals, thousands),
                "ModelFormatScientificNumber" => ($"Scientific{placesText}", "scientific", decimals, null),
                "ModelFormatCurrency" => ($"Currency ({(format.TryGetString("Symbol", out var symbol) ? symbol : "?")}){placesText}", "currency", decimals, null),
                "ModelFormatDate" => ($"Date ({(format.TryGetString("FormatString", out var pattern) ? pattern : "?")})", "date", null, null),
                "ModelFormatBoolean" => ("True/False", "boolean", null, null),
                _ => (type, null, null, null),
            };
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            return (null, null, null, null);
        }
    }

    private static DaxRelationshipReply[] ReadRelationships(DispatchObject model)
    {
        try
        {
            using var relationships = model.GetObject("ModelRelationships");
            var count = relationships?.GetInt32("Count") ?? 0;
            var result = new List<DaxRelationshipReply>(count);
            for (var i = 1; i <= count; i++)
            {
                using var one = relationships!.GetItem(i);
                if (one is null)
                {
                    continue;
                }

                using var fromTable = one.GetObject("ForeignKeyTable");
                using var fromColumn = one.GetObject("ForeignKeyColumn");
                using var toTable = one.GetObject("PrimaryKeyTable");
                using var toColumn = one.GetObject("PrimaryKeyColumn");
                result.Add(new DaxRelationshipReply(
                    fromTable?.GetString("Name") ?? "?",
                    fromColumn?.GetString("Name") ?? "?",
                    toTable?.GetString("Name") ?? "?",
                    toColumn?.GetString("Name") ?? "?",
                    !one.TryGetBool("Active", out var active) || active));
            }

            return [.. result];
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            Log.Info($"dax: relationships unreadable: {ex.Message}");
            return [];
        }
    }

    private string OpenDaxTab(string? project, string? name, bool allowNew)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            return DaxMutation(false, "open", project, name, null, "Which measure or query? None was given.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return DaxMutation(false, "open", project, name, null, refusal, null);
            }

            if (IsMeasureTab(name) && !allowNew)
            {
                var workbook = ReadDataModel(book, projectId!, display!);
                var found = workbook.Measures.FirstOrDefault(one => string.Equals(one.FullName, name, StringComparison.OrdinalIgnoreCase));
                if (found is null)
                {
                    CloseNameTab(name, display, DaxFace);
                    return DaxMutation(false, "open", display, name, null, $"{display} has no measure {name} any more.", workbook);
                }

                name = found.FullName;
            }

            OpenOrActivateNameTab(name, projectId!, DaxFace);
            return DaxMutation(true, "open", display, name, null, null, null);
        }
    }

    /// <summary>Finds a measure by name; the caller disposes it.</summary>
    private static DispatchObject? FindMeasure(DispatchObject measures, string name)
    {
        var count = measures.GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            var measure = measures.GetItem(i);
            if (measure is not null && string.Equals(measure.GetString("Name"), name, StringComparison.OrdinalIgnoreCase))
            {
                return measure;
            }

            measure?.Dispose();
        }

        return null;
    }

    /// <summary>
    /// Makes the page's measure changes, in order. The first Excel refuses stops the rest, and
    /// the answer says which and why - with a place in the formula when Excel gives one.
    /// </summary>
    private string ApplyDax(string? project, string body)
    {
        DaxApplyBody? request;
        try
        {
            request = string.IsNullOrWhiteSpace(body) ? null : JsonSerializer.Deserialize(body, DaxJsonContext.Default.DaxApplyBody);
        }
        catch (JsonException ex)
        {
            return DaxMutation(false, "apply", project, null, null, $"The page sent changes that could not be read: {ex.Message}", null);
        }

        if (request?.Changes is not { Length: > 0 } changes)
        {
            return DaxMutation(false, "apply", project, null, null, "The page sent no changes.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return DaxMutation(false, "apply", project, null, null, refusal, null);
            }

            using var model = book.GetObject("Model");
            using var measures = model?.GetObject("ModelMeasures");
            if (model is null || measures is null)
            {
                return DaxMutation(false, "apply", display, null, null, $"{display} has no Data Model to keep measures in.", null);
            }

            var done = new List<string>();
            foreach (var change in changes)
            {
                var label = change.NewName ?? change.Name ?? "the new measure";
                try
                {
                    var outcome = ApplyMeasureChange(model, measures, change);
                    if (outcome is not null)
                    {
                        return DaxMutation(false, "apply", display, label, Done(done), outcome, ReadDataModel(book, projectId!, display!));
                    }

                    done.Add(label);
                }
                // A refusal Excel describes comes from the dispatch layer as InvalidOperationException
                // (the description it wrote); one it does not describe, as COMException.
                catch (Exception ex) when (ex is COMException or InvalidOperationException)
                {
                    var (message, line, column) = DaxEngine.MeasureRefusal(ex.Message);
                    Log.Info($"dax: Excel refused [{label}] in {display}: {message}");
                    return DaxMutation(false, "apply", display, label, Done(done), $"Excel refused [{label}]: {message}",
                        ReadDataModel(book, projectId!, display!), line, column);
                }
            }

            RefreshDaxTabs(projectId!, display!, changes);
            return DaxMutation(true, "apply", display, null, Done(done) ?? "Nothing to change.", null, ReadDataModel(book, projectId!, display!));
        }

        static string? Done(List<string> names) => names.Count == 0
            ? null
            : names.Count == 1 ? $"Applied [{names[0]}]." : $"Applied {names.Count} measures: {string.Join(", ", names.Select(one => $"[{one}]"))}.";
    }

    /// <summary>One change; null when made, else why not (a refusal by Excel itself is thrown).</summary>
    private static string? ApplyMeasureChange(DispatchObject model, DispatchObject measures, DaxMeasureChange change)
    {
        if (change.Create == true || change.Name is null)
        {
            var name = (change.NewName ?? string.Empty).Trim();
            if (name.Length == 0)
            {
                return "A new measure needs a name.";
            }

            using (var existing = FindMeasure(measures, name))
            {
                if (existing is not null)
                {
                    return $"The model already has a measure called [{name}].";
                }
            }

            using var tables = model.GetObject("ModelTables");
            using var table = string.IsNullOrWhiteSpace(change.Table) || tables is null ? null : FindByName(tables, change.Table);
            if (table is null)
            {
                return $"The model has no table called '{change.Table}' to keep [{name}] on.";
            }

            using var general = model.GetObject("ModelFormatGeneral");
            using var added = measures.CallWith("Add", name, table, change.Formula ?? string.Empty, general,
                string.IsNullOrEmpty(change.Description) ? null : change.Description);
            return null;
        }

        using var measure = FindMeasure(measures, change.Name);
        if (measure is null)
        {
            return change.Delete == true ? null : $"The model has no measure called [{change.Name}] any more.";
        }

        if (change.Delete == true)
        {
            measure.Invoke("Delete");
            return null;
        }

        var current = measure.GetString("Formula") ?? string.Empty;
        if (change.Base is { Length: > 0 } seen && !string.Equals(HashOf(current), seen, StringComparison.Ordinal))
        {
            return $"[{change.Name}] changed in Excel after it was opened here, so it was not written over. Copy what you need, discard your changes to see Excel's version, and apply again.";
        }

        if (change.Formula is { } formula && !string.Equals(formula.ReplaceLineEndings("\n").TrimEnd(), current.ReplaceLineEndings("\n").TrimEnd(), StringComparison.Ordinal))
        {
            measure.SetString("Formula", formula);
        }

        if (change.Description is { } description && !string.Equals(description, measure.GetString("Description") ?? string.Empty, StringComparison.Ordinal))
        {
            measure.SetString("Description", description);
        }

        if (!string.IsNullOrWhiteSpace(change.Table))
        {
            using var associated = measure.GetObject("AssociatedTable");
            if (!string.Equals(associated?.GetString("Name"), change.Table, StringComparison.OrdinalIgnoreCase))
            {
                using var tables = model.GetObject("ModelTables");
                using var table = tables is null ? null : FindByName(tables, change.Table);
                if (table is null)
                {
                    return $"The model has no table called '{change.Table}'.";
                }

                measure.SetObject("AssociatedTable", table);
            }
        }

        if (change.NewName is { Length: > 0 } newName && !string.Equals(newName, change.Name, StringComparison.Ordinal))
        {
            using (var clash = string.Equals(newName, change.Name, StringComparison.OrdinalIgnoreCase) ? null : FindMeasure(measures, newName))
            {
                if (clash is not null)
                {
                    return $"The model already has a measure called [{newName}].";
                }
            }

            measure.SetString("Name", newName);
        }

        return null;
    }

    private static DispatchObject? FindByName(DispatchObject collection, string name)
    {
        var count = collection.GetInt32("Count");
        for (var i = 1; i <= count; i++)
        {
            var item = collection.GetItem(i);
            if (item is not null && string.Equals(item.GetString("Name"), name, StringComparison.OrdinalIgnoreCase))
            {
                return item;
            }

            item?.Dispose();
        }

        return null;
    }

    /// <summary>After a rename or a delete, the measure's tab follows: renamed, or closed.</summary>
    private void RefreshDaxTabs(string projectId, string display, DaxMeasureChange[] changes)
    {
        var changed = false;
        foreach (var change in changes)
        {
            if (change.Name is null)
            {
                continue;
            }

            var tab = MeasureTabName(change.Name);
            if (change.Delete == true)
            {
                changed |= CloseNameTab(tab, display, DaxFace, publish: false);
                continue;
            }

            if (change.NewName is { Length: > 0 } newName && !string.Equals(newName, change.Name, StringComparison.Ordinal))
            {
                var at = _nameTabs.FindIndex(one => SameNameTab(one, tab, projectId, DaxFace));
                if (at >= 0)
                {
                    var renamed = _nameTabs[at] with { FullName = MeasureTabName(newName) };
                    if (_activeNameTab == _nameTabs[at])
                    {
                        _activeNameTab = renamed;
                    }

                    _nameTabs[at] = renamed;
                    changed = true;
                }
            }
        }

        if (changed)
        {
            PublishModules();
        }
    }

    /// <summary>Sets how a measure's values are shown, through the Model's format objects.</summary>
    private string FormatMeasure(string? project, string body)
    {
        DaxFormatBody? request;
        try
        {
            request = string.IsNullOrWhiteSpace(body) ? null : JsonSerializer.Deserialize(body, DaxJsonContext.Default.DaxFormatBody);
        }
        catch (JsonException ex)
        {
            return DaxMutation(false, "format", project, null, null, $"The page sent a format that could not be read: {ex.Message}", null);
        }

        if (request?.Name is not { Length: > 0 } name)
        {
            return DaxMutation(false, "format", project, null, null, "Which measure? None was given.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return DaxMutation(false, "format", project, name, null, refusal, null);
            }

            try
            {
                using var model = book.GetObject("Model");
                using var measures = model?.GetObject("ModelMeasures");
                using var measure = measures is null ? null : FindMeasure(measures, name);
                if (model is null || measure is null)
                {
                    return DaxMutation(false, "format", display, name, null, $"{display} has no measure [{name}].", null);
                }

                var decimals = Math.Clamp(request.Decimals ?? 2, 0, 15);
                var thousands = request.Thousands ?? true;
                using var format = request.Kind switch
                {
                    "decimal" => model.CallWith("ModelFormatDecimalNumber", thousands, decimals),
                    "whole" => model.CallWith("ModelFormatWholeNumber", thousands),
                    "percentage" => model.CallWith("ModelFormatPercentageNumber", thousands, decimals),
                    "scientific" => model.CallWith("ModelFormatScientificNumber", decimals),
                    "currency" => model.CallWith("ModelFormatCurrency", request.Symbol ?? "$", decimals),
                    "boolean" => model.GetObject("ModelFormatBoolean"),
                    _ => model.GetObject("ModelFormatGeneral"),
                };
                if (format is null)
                {
                    return DaxMutation(false, "format", display, name, null, $"Excel has no '{request.Kind}' format for measures.", null);
                }

                measure.SetObjectByValue("FormatInformation", format);
                return DaxMutation(true, "format", display, name, $"[{name}] is shown as {DescribeFormat(measure).Label ?? request.Kind} now.", null, ReadDataModel(book, projectId!, display!));
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                return DaxMutation(false, "format", display, name, null, $"Excel refused the format: {ex.Message}", null);
            }
        }
    }

    /// <summary>
    /// Runs a DAX query (or a DMV's SELECT) against a workbook's model and sends back its rows,
    /// shaped as the Power Query preview's so the page's grid shows them.
    /// </summary>
    private string RunDaxQuery(string? project, string body)
    {
        var watch = Stopwatch.StartNew();
        DaxQueryBody? request;
        try
        {
            request = string.IsNullOrWhiteSpace(body) ? null : JsonSerializer.Deserialize(body, DaxJsonContext.Default.DaxQueryBody);
        }
        catch (JsonException ex)
        {
            return QueryRefusal(project, $"The page sent a query that could not be read: {ex.Message}", watch);
        }

        var text = request?.Query?.Trim();
        if (string.IsNullOrEmpty(text))
        {
            return QueryRefusal(project, "There is no query to run: write one, such as EVALUATE 'Sales'.", watch);
        }

        var maxRows = Math.Clamp(request!.MaxRows ?? 1000, 1, MostDaxRows);
        var (book, _, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return QueryRefusal(project, refusal ?? "No workbook.", watch);
            }

            using var connections = book.GetObject("Connections");
            using var modelConnection = connections is null ? null : FindDataModelConnection(connections);
            if (modelConnection is null)
            {
                return QueryRefusal(display, $"{display} has nothing in its Data Model. Add a table to it first (Power Pivot > Add to Data Model, or load a query to the Data Model).", watch);
            }

            using var model = book.GetObject("Model");
            using var dataModelConnection = model?.GetObject("DataModelConnection");
            using var connection = dataModelConnection?.GetObject("ModelConnection");
            using var ado = connection?.GetObject("ADOConnection");
            if (ado is null)
            {
                return QueryRefusal(display, $"The Data Model of {display} gave no connection to query.", watch);
            }

            DispatchObject? records;
            try
            {
                records = ado.CallObject("Execute", text);
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                return JsonSerializer.Serialize(QueryFailure(display, ado, ex, watch), PowerQueryJsonContext.Default.PowerQueryPreviewReply);
            }

            using (records)
            {
                if (records is null)
                {
                    return QueryRefusal(display, "The query gave back nothing to show.", watch);
                }

                return JsonSerializer.Serialize(ReadQueryRows(display, records, maxRows, watch), PowerQueryJsonContext.Default.PowerQueryPreviewReply);
            }
        }
    }

    private static PowerQueryPreviewReply ReadQueryRows(string? display, DispatchObject records, int maxRows, Stopwatch watch)
    {
        try
        {
            using var fields = records.GetObject("Fields");
            var fieldCount = fields?.GetInt32("Count") ?? 0;
            var raw = new string[fieldCount];
            for (var c = 0; c < fieldCount; c++)
            {
                using var field = fields!.GetItem(c);
                raw[c] = field?.GetString("Name") ?? $"Column{c + 1}";
            }

            // Short titles, unless two would read alike: those keep their whole names.
            var names = raw.Select(ColumnTitle).ToArray();
            var clashes = names.GroupBy(one => one, StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1).Select(group => group.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
            for (var c = 0; c < fieldCount; c++)
            {
                if (clashes.Contains(names[c]))
                {
                    names[c] = raw[c];
                }
            }

            ComCellValue[][] matrix = [];
            if (fieldCount > 0 && (!records.TryGetBool("EOF", out var empty) || !empty))
            {
                matrix = records.ReadAdoGetRowsMatrix(maxRows + 1, fieldCount);
            }

            var truncated = matrix.Length > maxRows;
            if (truncated)
            {
                matrix = matrix[..maxRows];
            }

            return new PowerQueryPreviewReply(
                Ok: true,
                Project: display,
                ProjectId: null,
                QueryName: null,
                Step: null,
                Source: "dax",
                Kind: "table",
                ElapsedMs: watch.ElapsedMilliseconds,
                Draft: false,
                Truncated: truncated,
                TotalRows: truncated ? null : matrix.Length,
                VisibleColumns: fieldCount,
                TotalColumns: fieldCount,
                TruncatedColumns: false,
                SheetRange: null,
                Columns: BuildInferredColumns(names, matrix),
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
                records.Invoke("Close");
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                // Closed already.
            }
        }

        // "Sales[Region]" stays, so two tables' columns of one name stay apart; "[Total]" is "Total".
        // An MDX query's flattened columns ([Sales].[Region].[Region].[MEMBER_CAPTION]) are named
        // for their level or member.
        static string ColumnTitle(string raw) =>
            raw.Contains("].[", StringComparison.Ordinal) ? MdxEngine.ColumnTitle(raw)
            : raw.Length > 2 && raw[0] == '[' && raw[^1] == ']' ? raw[1..^1].Replace("]]", "]", StringComparison.Ordinal) : raw;
    }

    /// <summary>
    /// A refused query, with the engine's message: ADO carries only the engine's code, which the
    /// engine's resource file turns back into the message it would have written.
    /// </summary>
    private static PowerQueryPreviewReply QueryFailure(string? display, DispatchObject ado, Exception ex, Stopwatch watch)
    {
        int? native = null;
        string? description = null;
        try
        {
            using var errors = ado.GetObject("Errors");
            if (errors is not null && errors.GetInt32("Count") > 0)
            {
                using var first = errors.GetItem(0);
                if (first is not null && first.TryGetInt32("NativeError", out var engineCode))
                {
                    native = engineCode;
                }

                description = first?.TryGetString("Description", out var said) == true && !string.IsNullOrWhiteSpace(said) ? said : null;
            }
        }
        catch (Exception reading) when (reading is COMException or InvalidOperationException)
        {
            Log.Info($"dax: the query's error could not be read: {reading.Message}");
        }

        var template = native is { } nativeCode && DaxEngine.MessageIdOf(nativeCode) is { } id ? Win32.DataModelMessage(id) : null;
        var message = description
            ?? (template is not null ? DaxEngine.FillBlanks(template) : null)
            ?? (ex is InvalidOperationException ? ex.Message : null)
            ?? "The Data Model refused the query without saying why.";
        var code = native is { } shown ? DaxEngine.CodeText(shown) : $"0x{unchecked((uint)ex.HResult):X8}";
        var detail = $"Engine error {code}. Excel's Data Model does not say which name or where; the editor's squiggles show what it can check.";
        Log.Info($"dax: query refused in {display}: {code} {message}");
        // Ok with an error kind, as Power Query's evaluation errors are: the grid shows it as an
        // error card (message and detail), not as a preview it could not make.
        return new PowerQueryPreviewReply(
            Ok: true,
            Project: display,
            ProjectId: null,
            QueryName: null,
            Step: null,
            Source: "dax",
            Kind: "error",
            ElapsedMs: watch.ElapsedMilliseconds,
            Draft: false,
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
            EvaluationError: new PowerQueryPreviewError("DAX Error", message, detail),
            Refusal: null);
    }

    private static string QueryRefusal(string? project, string refusal, Stopwatch watch) =>
        JsonSerializer.Serialize(
            new PowerQueryPreviewReply(false, project, null, null, null, "dax", "none", watch.ElapsedMilliseconds, false, false,
                null, null, null, null, null, null, null, null, null, null, null, null, null, null, refusal),
            PowerQueryJsonContext.Default.PowerQueryPreviewReply);

    /// <summary>
    /// The engine's DAX functions, from any workbook with a model (the engine is the same for all);
    /// read once and kept.
    /// </summary>
    private DaxFunctionsReply DaxFunctions(string? project)
    {
        if (_daxFunctions is { } known)
        {
            return new DaxFunctionsReply(true, known, null);
        }

        var openBooks = SnapshotOpenWorkbooks();
        try
        {
            var candidates = openBooks
                .OrderBy(pair => string.Equals(pair.Key, project, StringComparison.OrdinalIgnoreCase) ? 0 : 1)
                .Select(pair => pair.Value);
            foreach (var book in candidates)
            {
                using var connections = book.GetObject("Connections");
                using var modelConnection = connections is null ? null : FindDataModelConnection(connections);
                if (modelConnection is null)
                {
                    continue;
                }

                using var model = book.GetObject("Model");
                using var dataModelConnection = model?.GetObject("DataModelConnection");
                using var connection = dataModelConnection?.GetObject("ModelConnection");
                using var ado = connection?.GetObject("ADOConnection");
                if (ado is null)
                {
                    continue;
                }

                var functions = ReadDaxFunctions(ado);
                if (functions.Length > 0)
                {
                    _daxFunctions = functions;
                    Log.Info($"dax: the engine knows {functions.Length} DAX functions");
                    return new DaxFunctionsReply(true, functions, null);
                }
            }
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            Log.Info($"dax: the engine's functions could not be read: {ex.Message}");
            return new DaxFunctionsReply(false, [], $"The engine's DAX functions could not be read: {ex.Message}");
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new DaxFunctionsReply(false, [], "No open workbook has a Data Model, so there is no engine to ask for its functions.");
    }

    private static DaxFunctionReply[] ReadDaxFunctions(DispatchObject ado)
    {
        using var records = ado.CallObject("Execute", "SELECT * FROM $SYSTEM.MDSCHEMA_FUNCTIONS");
        if (records is null)
        {
            return [];
        }

        var result = new Dictionary<string, DaxFunctionReply>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var fields = records.GetObject("Fields");
            using var nameField = fields?.GetItem("FUNCTION_NAME");
            using var descriptionField = fields?.GetItem("DESCRIPTION");
            using var originField = fields?.GetItem("ORIGIN");
            using var groupField = fields?.GetItem("INTERFACE_NAME");
            using var parametersField = fields?.GetItem("PARAMETERINFO");
            if (nameField is null || originField is null)
            {
                return [];
            }

            while (!records.TryGetBool("EOF", out var end) || !end)
            {
                var origin = originField.TryGetInt32("Value", out var o) ? o : 0;
                if (origin is DaxOriginTable or DaxOriginScalar && nameField.GetString("Value") is { Length: > 0 } name && !result.ContainsKey(name))
                {
                    var description = descriptionField is not null && descriptionField.TryGetString("Value", out var said) ? said : null;
                    var group = groupField is not null && groupField.TryGetString("Value", out var family) ? family : null;
                    result[name] = new DaxFunctionReply(name, description, group, ReadParameters(parametersField));
                }

                records.Invoke("MoveNext");
            }
        }
        finally
        {
            try
            {
                records.Invoke("Close");
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                // Closed already.
            }
        }

        return [.. result.Values.OrderBy(one => one.Name, StringComparer.OrdinalIgnoreCase)];

        // PARAMETERINFO is a rowset of its own in each row: NAME, DESCRIPTION, OPTIONAL, REPEATABLE.
        static DaxParameterReply[] ReadParameters(DispatchObject? field)
        {
            if (field is null)
            {
                return [];
            }

            try
            {
                using var rows = field.GetObject("Value");
                if (rows is null)
                {
                    return [];
                }

                var parameters = new List<DaxParameterReply>();
                using var columns = rows.GetObject("Fields");
                using var name = columns?.GetItem("NAME");
                using var description = columns?.GetItem("DESCRIPTION");
                using var optional = columns?.GetItem("OPTIONAL");
                using var repeatable = columns?.GetItem("REPEATABLE");
                while (name is not null && (!rows.TryGetBool("EOF", out var end) || !end))
                {
                    parameters.Add(new DaxParameterReply(
                        name.GetString("Value") ?? "?",
                        description is not null && description.TryGetString("Value", out var said) ? said : null,
                        optional is not null && optional.TryGetBool("Value", out var isOptional) && isOptional,
                        repeatable is not null && repeatable.TryGetBool("Value", out var isRepeatable) && isRepeatable));
                    rows.Invoke("MoveNext");
                }

                return [.. parameters];
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                return [];
            }
        }
    }

    private static string DaxMutation(bool ok, string action, string? project, string? name, string? detail, string? refusal, DaxWorkbookReply? workbook, int? line = null, int? column = null) =>
        JsonSerializer.Serialize(new DaxMutationReply(ok, action, project, name, detail, refusal, workbook, line, column), DaxJsonContext.Default.DaxMutationReply);
}
