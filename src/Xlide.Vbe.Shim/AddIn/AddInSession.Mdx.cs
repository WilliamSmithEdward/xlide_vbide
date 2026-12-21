using System.Runtime.InteropServices;
using System.Text.Json;
using Xlide.Vbe.Core.Dax;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Dax;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * MDX: queries against a workbook's Data Model as a cube ([Model]), and the named sets of the
 * PivotTables built on it - the MDX a workbook keeps.
 *
 *   - A query runs through the model's own ADO connection, as a DAX query does (the engine takes
 *     both), and comes back flattened: a column per row level, then one per column member.
 *   - The cube's shape for completion comes from the MDSCHEMA rowsets (dimensions, hierarchies,
 *     levels, measures) of the cube named Model, and the engine's MDX functions from
 *     MDSCHEMA_FUNCTIONS (ORIGIN 1), forms and parameter lists as it writes them.
 *   - A set is a PivotTable's CalculatedMember of type xlCalculatedSet. Excel writes a set once:
 *     its Formula, Name, Dynamic and DisplayFolder are read-only. So a change is the old set
 *     deleted and a new one added; a refused one puts the old set back. A set placed on the
 *     PivotTable keeps its place when one of the same name comes back (seen 2026-12-20).
 *
 * Data Model PivotTables take no MDX calculated measures or members (Excel refuses them; the
 * model's measures are DAX), so sets are all there is to edit.
 *
 * Tabs: the "mdx" face. A query's tab is named for the query (MDX Query 1), and its text the page
 * keeps; a set's is the set and its PivotTable ([Top Two] @ Pivot!PT1). Requests come over the
 * names channel with an "mdx." prefix.
 */
internal sealed partial class AddInSession
{
    private const string MdxActionPrefix = "mdx.";

    /// <summary>The face an MDX query's or a PivotTable set's tab wears.</summary>
    private const string MdxFace = "mdx";

    /// <summary>MDSCHEMA_FUNCTIONS' ORIGIN for MDX's own functions.</summary>
    private const int MdxOrigin = 1;

    /// <summary>The cube a workbook's Data Model is to MDX.</summary>
    private const string ModelCube = "Model";

    /// <summary>XlCalculatedMemberType.xlCalculatedSet.</summary>
    private const int CalculatedSetType = 1;

    /// <summary>The engine's MDX functions, read once.</summary>
    private MdxFunctionReply[]? _mdxFunctions;

    /// <summary>Excel's "busy" (VBA error 50290): it answers this for a moment while the Data Model's engine starts.</summary>
    private const int ExcelBusy = unchecked((int)0x800AC472);

    /// <summary>
    /// Runs a read, again for a moment while Excel says it is busy. Reading the model's tables for
    /// DAX starts the engine, and a PivotTable read sets it working; for some seconds after, Excel
    /// refuses even Connections.Item with 0x800AC472 - just when the page's MDX requests arrive
    /// (seen 2026-12-20, from 3 to 20 seconds). Longer than a second would hold up every other
    /// request, so past that the answer says Busy and the page asks again later.
    /// </summary>
    private static T WhileExcelBusy<T>(Func<T> read)
    {
        for (var attempt = 1; ; attempt++)
        {
            try
            {
                return read();
            }
            catch (COMException ex) when (ex.HResult == ExcelBusy && attempt < 5)
            {
                Thread.Sleep(200);
            }
        }
    }

    private static bool IsExcelBusy(Exception ex) => ex is COMException { HResult: ExcelBusy };

    private const string BusyRefusal = "Excel is busy (the Data Model's engine is working); xlide asks again in a moment.";

    private string HandleMdxOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var project);
        args.TryGetValue("name", out var name);

        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return action.ToLowerInvariant() switch
            {
                "list" => JsonSerializer.Serialize(new MdxListReply(true, HostApp.Name, [], null), MdxJsonContext.Default.MdxListReply),
                "functions" => JsonSerializer.Serialize(new MdxFunctionsReply(false, [], "MDX belongs to Excel's Data Model."), MdxJsonContext.Default.MdxFunctionsReply),
                _ => MdxMutation(false, action, project, name, null, "MDX belongs to Excel's Data Model.", null),
            };
        }

        switch (action.ToLowerInvariant())
        {
            case "list":
                return JsonSerializer.Serialize(GatherMdx(), MdxJsonContext.Default.MdxListReply);
            case "schema":
                return JsonSerializer.Serialize(MdxSchema(project), MdxJsonContext.Default.MdxSchemaReply);
            case "functions":
                return JsonSerializer.Serialize(MdxFunctions(project), MdxJsonContext.Default.MdxFunctionsReply);
            case "open":
                return OpenMdxTab(project, name, args.TryGetValue("allowNew", out var allow) && allow == "1");
            case "close":
                var closed = !string.IsNullOrWhiteSpace(name) && CloseNameTab(name, project, MdxFace);
                return MdxMutation(true, "close", project, name, closed ? "closed" : null, null, null);
            case "apply":
                return ApplyMdx(project, body);
            case "query":
                // The same connection runs MDX; the rows come back as a DAX query's do.
                return RunDaxQuery(project, body);
            default:
                return MdxMutation(false, action, project, name, null, $"Unknown MDX action '{action}'.", null);
        }
    }

    private MdxListReply GatherMdx()
    {
        var results = new List<MdxWorkbookReply>();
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
                    results.Add(ReadModelPivots(book, projectId, display));
                    continue;
                }

                using var addIn = FindWorkbookWithRetry(display);
                if (addIn is not null)
                {
                    results.Add(ReadModelPivots(addIn, projectId, display));
                }
            }
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new MdxListReply(true, HostApp.Name, [.. results], null);
    }

    /// <summary>A workbook's PivotTables on its Data Model, with their sets. A workbook with an empty model has none.</summary>
    private static MdxWorkbookReply ReadModelPivots(DispatchObject book, string projectId, string display)
    {
        try
        {
            return WhileExcelBusy(() => ReadModelPivotsOnce(book, projectId, display));
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            if (IsExcelBusy(ex))
            {
                Log.Info($"mdx: Excel was busy; the PivotTables of {display} are asked for again later");
                return new MdxWorkbookReply(projectId, display, true, [], [], BusyRefusal, Busy: true);
            }

            Log.Info($"mdx: the PivotTables of {display} could not be read: {ex.Message}");
            return new MdxWorkbookReply(projectId, display, true, [], [], $"The PivotTables of {display} could not be read: {ex.Message}");
        }
    }

    private static MdxWorkbookReply ReadModelPivotsOnce(DispatchObject book, string projectId, string display)
    {
        using (var connections = book.GetObject("Connections"))
        {
            using var modelConnection = connections is null ? null : FindDataModelConnection(connections);
            if (modelConnection is null)
            {
                return new MdxWorkbookReply(projectId, display, false, [], [], null);
            }
        }

        var pivots = new List<MdxPivotReply>();
        var sets = new List<MdxSetReply>();
        using var sheets = book.GetObject("Worksheets");
        var sheetCount = sheets?.GetInt32("Count") ?? 0;
        for (var s = 1; s <= sheetCount; s++)
        {
            using var sheet = sheets!.GetItem(s);
            var sheetName = sheet?.GetString("Name");
            using var tables = sheet?.CallObject("PivotTables");
            var tableCount = tables?.GetInt32("Count") ?? 0;
            for (var t = 1; t <= tableCount; t++)
            {
                using var pivot = tables!.GetItem(t);
                if (pivot is null || sheetName is null || !IsModelPivot(pivot))
                {
                    continue;
                }

                var name = pivot.GetString("Name") ?? $"PivotTable{t}";
                var mdx = pivot.TryGetString("MDX", out var said) ? said : null;
                pivots.Add(new MdxPivotReply(sheetName, name, mdx));
                sets.AddRange(ReadSets(pivot, sheetName, name));
            }
        }

        return new MdxWorkbookReply(projectId, display, true, [.. pivots], [.. sets], null);
    }

    /// <summary>Whether a PivotTable is built on the workbook's Data Model (an OLAP cache on the model's connection).</summary>
    private static bool IsModelPivot(DispatchObject pivot)
    {
        try
        {
            using var cache = pivot.CallObject("PivotCache");
            if (cache is null || !cache.TryGetBool("OLAP", out var olap) || !olap)
            {
                return false;
            }

            using var connection = cache.GetObject("WorkbookConnection");
            return connection is not null && connection.TryGetInt32("Type", out var type) && type == 7;
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            // A cache with no workbook connection (a worksheet range, an old OLAP file) is not the model's.
            return false;
        }
    }

    private static MdxSetReply[] ReadSets(DispatchObject pivot, string sheet, string pivotName)
    {
        var placed = PlacedFields(pivot);
        var sets = new List<MdxSetReply>();
        using var members = pivot.GetObject("CalculatedMembers");
        var count = members?.GetInt32("Count") ?? 0;
        for (var i = 1; i <= count; i++)
        {
            using var member = members!.GetItem(i);
            if (member is null || !member.TryGetInt32("Type", out var type) || type != CalculatedSetType)
            {
                continue;
            }

            var name = member.GetString("Name") ?? "";
            var formula = member.GetString("Formula") ?? "";
            var dynamic = member.TryGetBool("Dynamic", out var isDynamic) && isDynamic;
            var folder = member.TryGetString("DisplayFolder", out var shelf) && !string.IsNullOrEmpty(shelf) ? shelf : null;
            sets.Add(new MdxSetReply(MdxEngine.SetTabName(name, sheet, pivotName), name, sheet, pivotName, formula, dynamic, folder, placed.Contains(name), HashOf(formula)));
        }

        return [.. sets];
    }

    /// <summary>The cube fields on a PivotTable's rows, columns or filters now.</summary>
    private static HashSet<string> PlacedFields(DispatchObject pivot)
    {
        var placed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        try
        {
            using var fields = pivot.GetObject("CubeFields");
            var count = fields?.GetInt32("Count") ?? 0;
            for (var i = 1; i <= count; i++)
            {
                using var field = fields!.GetItem(i);
                if (field is not null && field.TryGetInt32("Orientation", out var orientation) && orientation != 0 && field.GetString("Name") is { } name)
                {
                    placed.Add(name);
                }
            }
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            // Not knowing where fields are only loses the mark.
        }

        return placed;
    }

    private string OpenMdxTab(string? project, string? name, bool allowNew)
    {
        if (string.IsNullOrWhiteSpace(name))
        {
            return MdxMutation(false, "open", project, name, null, "Which query or set? None was given.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return MdxMutation(false, "open", project, name, null, refusal, null);
            }

            if (MdxEngine.TrySetOfTab(name, out _) && !allowNew)
            {
                var workbook = ReadModelPivots(book, projectId!, display!);
                var found = workbook.Sets.FirstOrDefault(one => string.Equals(one.FullName, name, StringComparison.OrdinalIgnoreCase));
                if (found is null)
                {
                    CloseNameTab(name, display, MdxFace);
                    return MdxMutation(false, "open", display, name, null, $"{display} has no set {name} any more.", workbook);
                }

                name = found.FullName;
            }

            OpenOrActivateNameTab(name, projectId!, MdxFace);
            return MdxMutation(true, "open", display, name, null, null, null);
        }
    }

    /// <summary>
    /// Makes the page's set changes, in order. The first Excel refuses stops the rest, puts the
    /// set it replaced back, and the answer says why - with a place in the formula when Excel gives one.
    /// </summary>
    private string ApplyMdx(string? project, string body)
    {
        MdxApplyBody? request;
        try
        {
            request = string.IsNullOrWhiteSpace(body) ? null : JsonSerializer.Deserialize(body, MdxJsonContext.Default.MdxApplyBody);
        }
        catch (JsonException ex)
        {
            return MdxMutation(false, "apply", project, null, null, $"The page sent changes that could not be read: {ex.Message}", null);
        }

        if (request?.Changes is not { Length: > 0 } changes)
        {
            return MdxMutation(false, "apply", project, null, null, "The page sent no changes.", null);
        }

        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return MdxMutation(false, "apply", project, null, null, refusal, null);
            }

            var done = new List<string>();
            foreach (var change in changes)
            {
                var label = change.NewName ?? change.Name ?? "the new set";
                using var pivot = FindPivot(book, change.Sheet, change.Pivot);
                if (pivot is null)
                {
                    return MdxMutation(false, "apply", display, label, Done(done), $"{display} has no PivotTable {change.Pivot} on {change.Sheet} any more.", ReadModelPivots(book, projectId!, display!));
                }

                using var members = pivot.GetObject("CalculatedMembers");
                if (members is null)
                {
                    return MdxMutation(false, "apply", display, label, Done(done), $"{change.Pivot} takes no sets.", null);
                }

                var (outcome, line, column) = ApplySetChange(members, change);
                if (outcome is not null)
                {
                    Log.Info($"mdx: Excel refused {label} in {display}: {outcome}");
                    return MdxMutation(false, "apply", display, label, Done(done), outcome, ReadModelPivots(book, projectId!, display!), line, column);
                }

                done.Add(label);
            }

            RefreshMdxTabs(projectId!, display!, changes);
            return MdxMutation(true, "apply", display, null, Done(done) ?? "Nothing to change.", null, ReadModelPivots(book, projectId!, display!));
        }

        static string? Done(List<string> names) => names.Count == 0
            ? null
            : names.Count == 1 ? $"Applied {names[0]}." : $"Applied {names.Count} sets: {string.Join(", ", names)}.";
    }

    private static DispatchObject? FindPivot(DispatchObject book, string? sheetName, string? pivotName)
    {
        if (string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(pivotName))
        {
            return null;
        }

        try
        {
            using var sheets = book.GetObject("Worksheets");
            using var sheet = sheets is null ? null : FindByName(sheets, sheetName);
            using var tables = sheet?.CallObject("PivotTables");
            return tables is null ? null : FindByName(tables, pivotName);
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>One set change. Null when made; otherwise why not, and where in the formula.</summary>
    private static (string? Refusal, int? Line, int? Column) ApplySetChange(DispatchObject members, MdxSetChange change)
    {
        if (change.Create == true)
        {
            var name = SetName(change.NewName ?? change.Name);
            if (name is null || string.IsNullOrWhiteSpace(change.Formula))
            {
                return ("A new set needs a name and a formula.", null, null);
            }

            using (var clash = FindByName(members, name))
            {
                if (clash is not null)
                {
                    return ($"The PivotTable already has {name}.", null, null);
                }
            }

            return AddSet(members, name, change.Formula, change.Dynamic ?? false, change.DisplayFolder);
        }

        var current = SetName(change.Name);
        if (current is null)
        {
            return ("Which set? None was given.", null, null);
        }

        using var set = FindByName(members, current);
        if (set is null)
        {
            return ($"The PivotTable has no {current} any more.", null, null);
        }

        if (change.Delete == true)
        {
            try
            {
                set.Invoke("Delete");
                return (null, null, null);
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                return ($"Excel did not delete {current}: {ex.Message}", null, null);
            }
        }

        var oldFormula = set.GetString("Formula") ?? "";
        if (change.Base is { Length: > 0 } seen && !string.Equals(HashOf(oldFormula), seen, StringComparison.Ordinal))
        {
            return ($"{current} was changed in Excel since it was opened here. Reopen it to see Excel's version, then apply again.", null, null);
        }

        var oldDynamic = set.TryGetBool("Dynamic", out var wasDynamic) && wasDynamic;
        var oldFolder = set.TryGetString("DisplayFolder", out var shelf) && !string.IsNullOrEmpty(shelf) ? shelf : null;
        var newName = SetName(change.NewName) ?? current;
        var newFormula = change.Formula ?? oldFormula;
        var newDynamic = change.Dynamic ?? oldDynamic;
        var newFolder = change.DisplayFolder is null ? oldFolder : change.DisplayFolder.Length == 0 ? null : change.DisplayFolder;

        if (!string.Equals(newName, current, StringComparison.OrdinalIgnoreCase))
        {
            using var clash = FindByName(members, newName);
            if (clash is not null)
            {
                return ($"The PivotTable already has {newName}.", null, null);
            }
        }

        try
        {
            set.Invoke("Delete");
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            return ($"Excel did not let {current} be replaced: {ex.Message}", null, null);
        }

        var added = AddSet(members, newName, newFormula, newDynamic, newFolder);
        if (added.Refusal is null)
        {
            return added;
        }

        // Refused: the set that was there comes back as it was.
        var restored = AddSet(members, current, oldFormula, oldDynamic, oldFolder);
        if (restored.Refusal is not null)
        {
            Log.Error($"mdx: {current} could not be put back after Excel refused its change: {restored.Refusal}");
            return ($"{added.Refusal} {current} could not be put back either; its formula was: {oldFormula}", added.Line, added.Column);
        }

        return added;
    }

    private static (string? Refusal, int? Line, int? Column) AddSet(DispatchObject members, string name, string formula, bool dynamic, string? folder)
    {
        try
        {
            // Add(Name, Formula, SolveOrder, Type, Dynamic, DisplayFolder): a left-out argument takes Excel's default.
            using var added = members.CallWith("Add", name, formula, null, CalculatedSetType, dynamic, folder);
            return (null, null, null);
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            var (message, line, column) = MdxEngine.SetRefusal(ex.Message, name);
            return ($"Excel refused {name}: {message}", line, column);
        }
    }

    /// <summary>A set's name in brackets, as Excel keeps it: Top Two and [Top Two] are both [Top Two].</summary>
    private static string? SetName(string? name)
    {
        var trimmed = name?.Trim();
        if (string.IsNullOrEmpty(trimmed))
        {
            return null;
        }

        return trimmed[0] == '[' && trimmed[^1] == ']' ? trimmed : $"[{trimmed}]";
    }

    /// <summary>After a rename or a delete, the set's tab follows: renamed, or closed.</summary>
    private void RefreshMdxTabs(string projectId, string display, MdxSetChange[] changes)
    {
        var changed = false;
        foreach (var change in changes)
        {
            if (SetName(change.Name) is not { } name || change.Sheet is null || change.Pivot is null || change.Create == true)
            {
                continue;
            }

            var tab = MdxEngine.SetTabName(name, change.Sheet, change.Pivot);
            if (change.Delete == true)
            {
                changed |= CloseNameTab(tab, display, MdxFace, publish: false);
                continue;
            }

            if (SetName(change.NewName) is { } newName && !string.Equals(newName, name, StringComparison.Ordinal))
            {
                var at = _nameTabs.FindIndex(one => SameNameTab(one, tab, projectId, MdxFace));
                if (at >= 0)
                {
                    var renamed = _nameTabs[at] with { FullName = MdxEngine.SetTabName(newName, change.Sheet, change.Pivot) };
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

    /// <summary>The cube a workbook's Data Model is to MDX: its dimensions, hierarchies with their levels, and measures.</summary>
    private MdxSchemaReply MdxSchema(string? project)
    {
        var (book, _, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return new MdxSchemaReply(false, project, ModelCube, [], [], [], refusal);
            }

            try
            {
                using var ado = WhileExcelBusy(() => ModelAdoOf(book));
                if (ado is null)
                {
                    return new MdxSchemaReply(false, display, ModelCube, [], [], [], $"{display} has nothing in its Data Model.");
                }

                var dimensions = ReadCubeRows(ado, "MDSCHEMA_DIMENSIONS", ["DIMENSION_NAME", "DIMENSION_UNIQUE_NAME"])
                    .Select(row => new MdxDimensionReply(row[0] ?? "", row[1] ?? ""))
                    .ToArray();
                var levels = ReadCubeRows(ado, "MDSCHEMA_LEVELS", ["HIERARCHY_UNIQUE_NAME", "LEVEL_NAME", "LEVEL_UNIQUE_NAME", "LEVEL_NUMBER"])
                    .GroupBy(row => row[0] ?? "", StringComparer.OrdinalIgnoreCase)
                    .ToDictionary(
                        group => group.Key,
                        group => group.Select(row => new MdxLevelReply(row[1] ?? "", row[2] ?? "", int.TryParse(row[3], out var n) ? n : 0)).OrderBy(one => one.Number).ToArray(),
                        StringComparer.OrdinalIgnoreCase);
                var hierarchies = ReadCubeRows(ado, "MDSCHEMA_HIERARCHIES", ["DIMENSION_UNIQUE_NAME", "HIERARCHY_NAME", "HIERARCHY_UNIQUE_NAME", "HIERARCHY_DISPLAY_FOLDER"])
                    .Select(row => new MdxHierarchyReply(row[0] ?? "", row[1] ?? "", row[2] ?? "", string.IsNullOrEmpty(row[3]) ? null : row[3],
                        levels.TryGetValue(row[2] ?? "", out var own) ? own : []))
                    .ToArray();
                var measures = ReadCubeRows(ado, "MDSCHEMA_MEASURES", ["MEASURE_NAME", "MEASURE_UNIQUE_NAME", "MEASURE_IS_VISIBLE", "MEASUREGROUP_NAME", "MEASURE_DISPLAY_FOLDER"])
                    .Select(row => new MdxMeasureReply(row[0] ?? "", row[1] ?? "", !string.Equals(row[2], "False", StringComparison.OrdinalIgnoreCase),
                        string.IsNullOrEmpty(row[3]) ? null : row[3], string.IsNullOrEmpty(row[4]) ? null : row[4]))
                    .ToArray();
                return new MdxSchemaReply(true, display, ModelCube, dimensions, hierarchies, measures, null);
            }
            catch (Exception ex) when (ex is COMException or InvalidOperationException)
            {
                if (IsExcelBusy(ex))
                {
                    return new MdxSchemaReply(false, display, ModelCube, [], [], [], BusyRefusal, Busy: true);
                }

                Log.Info($"mdx: the cube of {display} could not be read: {ex.Message}");
                return new MdxSchemaReply(false, display, ModelCube, [], [], [], $"The cube of {display} could not be read: {ex.Message}");
            }
        }
    }

    /// <summary>The model's ADO connection, or null for a workbook with nothing in its model; the caller disposes it.</summary>
    private static DispatchObject? ModelAdoOf(DispatchObject book)
    {
        using (var connections = book.GetObject("Connections"))
        {
            using var modelConnection = connections is null ? null : FindDataModelConnection(connections);
            if (modelConnection is null)
            {
                return null;
            }
        }

        using var model = book.GetObject("Model");
        using var dataModelConnection = model?.GetObject("DataModelConnection");
        using var connection = dataModelConnection?.GetObject("ModelConnection");
        return connection?.GetObject("ADOConnection");
    }

    /// <summary>The rows of one schema rowset that belong to the cube named Model, as text, the columns asked for.</summary>
    private static List<string?[]> ReadCubeRows(DispatchObject ado, string rowset, string[] columns)
    {
        var rows = new List<string?[]>();
        using var records = ado.CallObject("Execute", $"SELECT * FROM $SYSTEM.{rowset}");
        if (records is null)
        {
            return rows;
        }

        try
        {
            using var fields = records.GetObject("Fields");
            using var cube = fields?.GetItem("CUBE_NAME");
            var wanted = columns.Select(one => fields?.GetItem(one)).ToArray();
            try
            {
                while (!records.TryGetBool("EOF", out var end) || !end)
                {
                    if (cube is not null && string.Equals(TextOf(cube), ModelCube, StringComparison.Ordinal))
                    {
                        rows.Add([.. wanted.Select(field => field is null ? null : TextOf(field))]);
                    }

                    records.Invoke("MoveNext");
                }
            }
            finally
            {
                foreach (var field in wanted)
                {
                    field?.Dispose();
                }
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

        return rows;

        // A field's value as text: a level's number (VT_UI4) reads "1", a measure's visibility (VT_BOOL) "True".
        static string? TextOf(DispatchObject field) => field.TryGetString("Value", out var text) ? text : null;
    }

    /// <summary>The engine's MDX functions, every form of each, from any workbook with a model; read once and kept.</summary>
    private MdxFunctionsReply MdxFunctions(string? project)
    {
        if (_mdxFunctions is { } known)
        {
            return new MdxFunctionsReply(true, known, null);
        }

        var openBooks = SnapshotOpenWorkbooks();
        try
        {
            foreach (var book in openBooks.OrderBy(pair => string.Equals(pair.Key, project, StringComparison.OrdinalIgnoreCase) ? 0 : 1).Select(pair => pair.Value))
            {
                using var ado = WhileExcelBusy(() => ModelAdoOf(book));
                if (ado is null)
                {
                    continue;
                }

                var functions = ReadMdxFunctions(ado);
                if (functions.Length > 0)
                {
                    _mdxFunctions = functions;
                    Log.Info($"mdx: the engine knows {functions.Length} MDX function forms");
                    return new MdxFunctionsReply(true, functions, null);
                }
            }
        }
        catch (Exception ex) when (ex is COMException or InvalidOperationException)
        {
            if (IsExcelBusy(ex))
            {
                return new MdxFunctionsReply(false, [], BusyRefusal, Busy: true);
            }

            Log.Info($"mdx: the engine's functions could not be read: {ex.Message}");
            return new MdxFunctionsReply(false, [], $"The engine's MDX functions could not be read: {ex.Message}");
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new MdxFunctionsReply(false, [], "No open workbook has a Data Model, so there is no engine to ask for its functions.");
    }

    private static MdxFunctionReply[] ReadMdxFunctions(DispatchObject ado)
    {
        using var records = ado.CallObject("Execute", "SELECT * FROM $SYSTEM.MDSCHEMA_FUNCTIONS");
        if (records is null)
        {
            return [];
        }

        var result = new List<MdxFunctionReply>();
        try
        {
            using var fields = records.GetObject("Fields");
            using var nameField = fields?.GetItem("FUNCTION_NAME");
            using var descriptionField = fields?.GetItem("DESCRIPTION");
            using var originField = fields?.GetItem("ORIGIN");
            using var groupField = fields?.GetItem("INTERFACE_NAME");
            using var parametersField = fields?.GetItem("PARAMETER_LIST");
            using var objectField = fields?.GetItem("OBJECT");
            if (nameField is null || originField is null)
            {
                return [];
            }

            while (!records.TryGetBool("EOF", out var end) || !end)
            {
                if (originField.TryGetInt32("Value", out var origin) && origin == MdxOrigin && nameField.GetString("Value") is { Length: > 0 } name)
                {
                    result.Add(new MdxFunctionReply(
                        name,
                        Text(descriptionField),
                        Text(groupField),
                        Text(parametersField),
                        Text(objectField)));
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

        return [.. result.OrderBy(one => one.Name, StringComparer.OrdinalIgnoreCase)];

        static string? Text(DispatchObject? field) =>
            field is not null && field.TryGetString("Value", out var text) && !string.IsNullOrEmpty(text) ? text : null;
    }

    private static string MdxMutation(bool ok, string action, string? project, string? name, string? detail, string? refusal, MdxWorkbookReply? workbook, int? line = null, int? column = null) =>
        JsonSerializer.Serialize(new MdxMutationReply(ok, action, project, name, detail, refusal, workbook, line, column), MdxJsonContext.Default.MdxMutationReply);
}
