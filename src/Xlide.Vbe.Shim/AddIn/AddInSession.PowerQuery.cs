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
        var actionLower = action.ToLowerInvariant();
        var body = request.Body ?? string.Empty;
        var onHostThread = Environment.CurrentManagedThreadId == _hostThreadId;

        // Static M catalog lookup runs on the page engine; never requires Excel COM.
        if (actionLower == "catalog")
        {
            if (onHostThread)
            {
                return InsideDoorHttpOnlyRefusal(action);
            }

            return HandlePowerQueryCatalogPool(args);
        }

        // Pure M text analyze/outline/format when a formula body is provided directly.
        if ((actionLower == "analyze" || actionLower == "outline" || actionLower == "format")
            && !string.IsNullOrWhiteSpace(body)
            && !args.ContainsKey("name"))
        {
            if (onHostThread)
            {
                return InsideDoorHttpOnlyRefusal(action);
            }

            return actionLower switch
            {
                "analyze" => HandlePowerQueryAnalyzePool(args, body),
                "outline" => HandlePowerQueryOutlinePool(args, body),
                _ => HandlePowerQueryFormatPool(args, body),
            };
        }

        // Everything else touches Excel workbooks.
        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return HandlePowerQueryOnHost(args, body);
        }

        switch (actionLower)
        {
            case "get":
                return HandlePowerQueryGetPool(args, onHostThread);

            case "analyze":
                return onHostThread ? InsideDoorHttpOnlyRefusal(action) : HandlePowerQueryAnalyzePool(args, body);

            case "outline":
                return onHostThread ? InsideDoorHttpOnlyRefusal(action) : HandlePowerQueryOutlinePool(args, body);

            case "lineage":
                return onHostThread ? InsideDoorHttpOnlyRefusal(action) : HandlePowerQueryLineagePool(args);

            case "references":
                return onHostThread ? InsideDoorHttpOnlyRefusal(action) : HandlePowerQueryReferencesPool(args);

            case "format":
                return onHostThread ? InsideDoorHttpOnlyRefusal(action) : HandlePowerQueryFormatPool(args, body);

            case "open" when ParseOptionalBool(args, "modal") == true:
            {
                if (onHostThread)
                {
                    return InsideDoorHttpOnlyRefusal("open (modal=1)");
                }

                args.TryGetValue("project", out var modalProj);
                args.TryGetValue("name", out var modalName);
                var openScript = $"window.xlidePowerQuery ? (window.xlidePowerQuery.openModal({(string.IsNullOrWhiteSpace(modalProj) ? "undefined" : JsonString(modalProj))}, {(string.IsNullOrWhiteSpace(modalName) ? "undefined" : JsonString(modalName))}), {{ ok: true, action: \"open\", detail: \"Opened Power Query modal workbench.\" }}) : {{ ok: false, action: \"open\", refusal: \"Power Query UI is not ready.\" }}";
                return RunPqPageJson("open", openScript);
            }

            case "update":
                return HandlePowerQueryUpdatePool(args, body, onHostThread);

            case "load":
                if (onHostThread)
                {
                    return InsideDoorHttpOnlyRefusal(action);
                }

                return CrossToHostWithBudget("powerquery", TimeSpan.FromSeconds(30), () => HandlePowerQueryOnHost(args, body));

            case "refresh":
            case "refreshall":
                if (onHostThread)
                {
                    return InsideDoorHttpOnlyRefusal(action);
                }

                return CrossToHostWithBudget("powerquery", TimeSpan.FromSeconds(30), () => HandlePowerQueryOnHost(args, body));

            default:
                return CrossToHostWithBudget("powerquery", TimeSpan.FromSeconds(5), () => HandlePowerQueryOnHost(args, body));
        }
    }

    private string InsideDoorHttpOnlyRefusal(string action) =>
        SerializeMutation(
            false,
            action,
            null,
            null,
            null,
            0,
            null,
            $"Power Query action '{action}' requires the HTTP door ({AgentBaseUrl()}/powerquery?action={Uri.EscapeDataString(action)}): it uses the page M engine or a blocking Excel refresh, which cannot wait on the host STA thread. Use '@<pid>/powerquery?...' from another session or call the HTTP URL directly.",
            null);

    private string RunPqPageJson(string action, string jsExpression, int budgetMs = 8000)
    {
        var (answered, _, result, error) = RunPageScript(jsExpression, null, budgetMs);
        if (!answered || error is not null)
        {
            return SerializeMutation(
                false,
                action,
                null,
                null,
                null,
                0,
                null,
                error ?? $"Power Query page service did not answer for '{action}'.",
                null);
        }

        return result;
    }

    private PowerQueryListReply? FetchSnapshotOnPool(string? projectArg)
    {
        var json = CrossToHostWithBudget(
            "powerquery",
            TimeSpan.FromSeconds(5),
            () => JsonSerializer.Serialize(
                GatherPowerQuerySnapshot(projectArg),
                PowerQueryJsonContext.Default.PowerQueryListReply));
        try
        {
            return JsonSerializer.Deserialize(json, PowerQueryJsonContext.Default.PowerQueryListReply);
        }
        catch
        {
            return null;
        }
    }

    private static (PowerQueryWorkbookReply? Workbook, PowerQueryItemReply? Query) FindQueryInSnapshot(
        PowerQueryListReply? snap,
        string? projectArg,
        string? nameArg)
    {
        if (snap is null || snap.Workbooks.Length == 0)
        {
            return (null, null);
        }

        var wb = !string.IsNullOrWhiteSpace(projectArg)
            ? snap.Workbooks.FirstOrDefault(w =>
                string.Equals(w.Display, projectArg, StringComparison.OrdinalIgnoreCase)
                || string.Equals(w.ProjectId, projectArg, StringComparison.OrdinalIgnoreCase))
            : null;

        if (wb is not null)
        {
            var q = string.IsNullOrWhiteSpace(nameArg)
                ? null
                : wb.Queries.FirstOrDefault(item => string.Equals(item.Name, nameArg, StringComparison.OrdinalIgnoreCase));
            return (wb, q);
        }

        if (!string.IsNullOrWhiteSpace(nameArg))
        {
            foreach (var candidate in snap.Workbooks)
            {
                var q = candidate.Queries.FirstOrDefault(item =>
                    string.Equals(item.Name, nameArg, StringComparison.OrdinalIgnoreCase));
                if (q is not null)
                {
                    return (candidate, q);
                }
            }
        }

        return (snap.Workbooks[0], null);
    }

    private string HandlePowerQueryGetPool(IReadOnlyDictionary<string, string> args, bool onHostThread)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var queryName = nameArg?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return JsonSerializer.Serialize(
                new PowerQueryGetReply(false, projectArg, null, null, null, null, null, "Query name is required (pass name=<query>)."),
                PowerQueryJsonContext.Default.PowerQueryGetReply);
        }

        var includeAnalysis = ParseOptionalBool(args, "includeAnalysis") ?? !onHostThread;
        if (includeAnalysis && onHostThread)
        {
            includeAnalysis = false;
        }

        var snap = onHostThread
            ? GatherPowerQuerySnapshot(projectArg)
            : FetchSnapshotOnPool(projectArg);

        var (wb, query) = FindQueryInSnapshot(snap, projectArg, queryName);
        if (wb is null)
        {
            return JsonSerializer.Serialize(
                new PowerQueryGetReply(false, projectArg, null, null, null, null, null, "Workbook project was not found."),
                PowerQueryJsonContext.Default.PowerQueryGetReply);
        }

        if (query is null)
        {
            return JsonSerializer.Serialize(
                new PowerQueryGetReply(false, wb.Display, wb.ProjectId, null, null, null, null, $"Query '{queryName}' was not found in '{wb.Display}'."),
                PowerQueryJsonContext.Default.PowerQueryGetReply);
        }

        var group = !string.IsNullOrWhiteSpace(query.GroupId)
            ? wb.Groups.FirstOrDefault(g => string.Equals(g.Id, query.GroupId, StringComparison.OrdinalIgnoreCase))
            : null;

        JsonElement? analysisEl = null;
        JsonElement? lineageEl = null;

        if (includeAnalysis)
        {
            var queryNamesJson = JsonSerializer.Serialize(
                wb.Queries.Select(q => q.Name).ToArray(),
                PowerQueryJsonContext.Default.StringArray);
            var inputsJson = JsonSerializer.Serialize(
                wb.Queries.Select(q => new PowerQueryFormulaInput(q.Name, q.Formula)).ToArray(),
                PowerQueryJsonContext.Default.PowerQueryFormulaInputArray);
            var script = $"window.xlidePowerQuery ? {{ analysis: window.xlidePowerQuery.analyze({JsonString(query.Formula)}, {queryNamesJson}, {JsonString(query.Name)}), lineage: window.xlidePowerQuery.lineage({inputsJson}, {JsonString(query.Name)}) }} : null";
            var (answered, _, pageJson, err) = RunPageScript(script, null, 8000);
            if (answered && err is null && !string.IsNullOrWhiteSpace(pageJson) && pageJson != "null")
            {
                try
                {
                    using var doc = JsonDocument.Parse(pageJson);
                    if (doc.RootElement.TryGetProperty("analysis", out var a))
                    {
                        analysisEl = a.Clone();
                    }

                    if (doc.RootElement.TryGetProperty("lineage", out var l))
                    {
                        lineageEl = l.Clone();
                    }
                }
                catch
                {
                    // Return query without enrichment if page payload could not be parsed.
                }
            }
        }

        return JsonSerializer.Serialize(
            new PowerQueryGetReply(true, wb.Display, wb.ProjectId, query, group, analysisEl, lineageEl, null),
            PowerQueryJsonContext.Default.PowerQueryGetReply);
    }

    private string HandlePowerQueryCatalogPool(Dictionary<string, string> args)
    {
        args.TryGetValue("name", out var name);
        args.TryGetValue("namespace", out var ns);
        args.TryGetValue("prefix", out var prefix);
        args.TryGetValue("search", out var search);
        args.TryGetValue("kind", out var kind);
        var limit = args.TryGetValue("limit", out var limRaw) && int.TryParse(limRaw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
            ? parsed
            : 80;

        var script = $"window.xlidePowerQuery ? window.xlidePowerQuery.catalog({{ name: {JsonString(name ?? string.Empty)}, namespace: {JsonString(ns ?? string.Empty)}, prefix: {JsonString(prefix ?? string.Empty)}, search: {JsonString(search ?? string.Empty)}, kind: {JsonString(kind ?? string.Empty)}, limit: {limit} }}) : {{ ok: false, refusal: \"Power Query catalog is not loaded on the editor page.\" }}";
        return RunPqPageJson("catalog", script);
    }

    private string HandlePowerQueryAnalyzePool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);

        string formula;
        string[] workbookQueryNames = [];
        string? resolvedName = nameArg;

        var snap = string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase)
            ? FetchSnapshotOnPool(projectArg)
            : null;
        var (wb, found) = FindQueryInSnapshot(snap, projectArg, nameArg);
        if (wb is not null)
        {
            workbookQueryNames = [.. wb.Queries.Select(q => q.Name)];
        }

        if (!string.IsNullOrWhiteSpace(body))
        {
            var parsedBody = ParseWriteBody(body);
            formula = parsedBody?.Formula ?? body;
            if (string.IsNullOrWhiteSpace(resolvedName))
            {
                resolvedName = parsedBody?.Name;
            }
        }
        else if (found is not null)
        {
            formula = found.Formula;
            resolvedName = found.Name;
        }
        else
        {
            return SerializeMutation(
                false,
                "analyze",
                projectArg,
                nameArg,
                null,
                0,
                null,
                string.IsNullOrWhiteSpace(nameArg)
                    ? "Pass name=<query> or POST an M formula body to analyze."
                    : $"Query '{nameArg}' was not found.",
                null);
        }

        var namesJson = JsonSerializer.Serialize(workbookQueryNames, PowerQueryJsonContext.Default.StringArray);
        var script = $"window.xlidePowerQuery ? window.xlidePowerQuery.analyze({JsonString(formula)}, {namesJson}, {(resolvedName is null ? "null" : JsonString(resolvedName))}) : {{ ok: false, refusal: \"Power Query analyzer is not loaded on the editor page.\" }}";
        return RunPqPageJson("analyze", script);
    }

    private string HandlePowerQueryOutlinePool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);

        string formula;
        if (!string.IsNullOrWhiteSpace(body))
        {
            var parsedBody = ParseWriteBody(body);
            formula = parsedBody?.Formula ?? body;
        }
        else
        {
            var snap = FetchSnapshotOnPool(projectArg);
            var (_, found) = FindQueryInSnapshot(snap, projectArg, nameArg);
            if (found is null)
            {
                return SerializeMutation(
                    false,
                    "outline",
                    projectArg,
                    nameArg,
                    null,
                    0,
                    null,
                    string.IsNullOrWhiteSpace(nameArg)
                        ? "Pass name=<query> or POST an M formula body to outline."
                        : $"Query '{nameArg}' was not found.",
                    null);
            }

            formula = found.Formula;
        }

        var script = $"window.xlidePowerQuery ? window.xlidePowerQuery.outline({JsonString(formula)}) : {{ ok: false, refusal: \"Power Query parser is not loaded on the editor page.\" }}";
        return RunPqPageJson("outline", script);
    }

    private string HandlePowerQueryLineagePool(Dictionary<string, string> args)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);

        var snap = FetchSnapshotOnPool(projectArg);
        var (wb, _) = FindQueryInSnapshot(snap, projectArg, nameArg);
        if (wb is null)
        {
            return SerializeMutation(false, "lineage", projectArg, nameArg, null, 0, null, "Workbook project was not found.", null);
        }

        var inputsJson = JsonSerializer.Serialize(
            wb.Queries.Select(q => new PowerQueryFormulaInput(q.Name, q.Formula)).ToArray(),
            PowerQueryJsonContext.Default.PowerQueryFormulaInputArray);
        var focusExpr = string.IsNullOrWhiteSpace(nameArg) ? "null" : JsonString(nameArg.Trim());
        var script = $"window.xlidePowerQuery ? Object.assign({{ project: {JsonString(wb.Display)} }}, window.xlidePowerQuery.lineage({inputsJson}, {focusExpr})) : {{ ok: false, refusal: \"Power Query lineage engine is not loaded on the editor page.\" }}";
        return RunPqPageJson("lineage", script);
    }

    private string HandlePowerQueryReferencesPool(Dictionary<string, string> args)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        if (string.IsNullOrWhiteSpace(nameArg))
        {
            return SerializeMutation(false, "references", projectArg, null, null, 0, null, "Query name is required (pass name=<query>).", null);
        }

        var snap = FetchSnapshotOnPool(projectArg);
        var (wb, _) = FindQueryInSnapshot(snap, projectArg, nameArg);
        if (wb is null)
        {
            return SerializeMutation(false, "references", projectArg, nameArg, null, 0, null, "Workbook project was not found.", null);
        }

        var inputsJson = JsonSerializer.Serialize(
            wb.Queries.Select(q => new PowerQueryFormulaInput(q.Name, q.Formula)).ToArray(),
            PowerQueryJsonContext.Default.PowerQueryFormulaInputArray);
        var script = $"window.xlidePowerQuery ? Object.assign({{ project: {JsonString(wb.Display)} }}, window.xlidePowerQuery.references({inputsJson}, {JsonString(nameArg.Trim())})) : {{ ok: false, refusal: \"Power Query reference engine is not loaded on the editor page.\" }}";
        return RunPqPageJson("references", script);
    }

    private string HandlePowerQueryFormatPool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var apply = ParseOptionalBool(args, "apply") == true;

        string formula;
        string? resolvedProject = projectArg;
        string? resolvedName = nameArg;

        if (!string.IsNullOrWhiteSpace(body))
        {
            var parsedBody = ParseWriteBody(body);
            formula = parsedBody?.Formula ?? body;
            if (string.IsNullOrWhiteSpace(resolvedName))
            {
                resolvedName = parsedBody?.Name;
            }
        }
        else
        {
            var snap = FetchSnapshotOnPool(projectArg);
            var (wb, found) = FindQueryInSnapshot(snap, projectArg, nameArg);
            if (wb is null || found is null)
            {
                return SerializeMutation(
                    false,
                    "format",
                    projectArg,
                    nameArg,
                    null,
                    0,
                    null,
                    string.IsNullOrWhiteSpace(nameArg)
                        ? "Pass name=<query> or POST an M formula body to format."
                        : $"Query '{nameArg}' was not found.",
                    null);
            }

            formula = found.Formula;
            resolvedProject = wb.Display;
            resolvedName = found.Name;
        }

        var script = $"window.xlidePowerQuery ? window.xlidePowerQuery.format({JsonString(formula)}) : {{ ok: false, refusal: \"Power Query formatter is not loaded on the editor page.\" }}";
        var formatJson = RunPqPageJson("format", script);
        if (!apply)
        {
            return formatJson;
        }

        if (string.IsNullOrWhiteSpace(resolvedName))
        {
            return SerializeMutation(false, "format", resolvedProject, null, null, 0, null, "apply=1 requires name=<query>.", null);
        }

        string? formatted = null;
        try
        {
            using var doc = JsonDocument.Parse(formatJson);
            if (doc.RootElement.TryGetProperty("formatted", out var f))
            {
                formatted = f.GetString();
            }
        }
        catch
        {
            // Fall through to refusal.
        }

        if (formatted is null)
        {
            return formatJson;
        }

        var updateArgs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["action"] = "update",
            ["name"] = resolvedName,
        };
        if (!string.IsNullOrWhiteSpace(resolvedProject))
        {
            updateArgs["project"] = resolvedProject;
        }

        var writeBody = JsonSerializer.Serialize(
            new PowerQueryWriteBody(resolvedName, null, formatted, null, null, null, null),
            PowerQueryJsonContext.Default.PowerQueryWriteBody);
        return CrossToHostWithBudget("powerquery", TimeSpan.FromSeconds(5), () => HandlePowerQueryOnHost(updateArgs, writeBody));
    }

    private string HandlePowerQueryUpdatePool(Dictionary<string, string> args, string body, bool onHostThread)
    {
        var payload = ParseWritePayload(args, body);
        var rewriteRefs = payload.RewriteReferences ?? false;
        var hasManualRelated = payload.RelatedUpdates is { Length: > 0 };

        if (rewriteRefs && !hasManualRelated && !string.IsNullOrWhiteSpace(payload.NewName))
        {
            if (onHostThread)
            {
                return InsideDoorHttpOnlyRefusal("update (rewriteReferences=1)");
            }

            args.TryGetValue("project", out var projectArg);
            var queryName = payload.Name?.Trim() ?? string.Empty;
            var newName = payload.NewName.Trim();
            if (!string.IsNullOrWhiteSpace(queryName) && !string.Equals(queryName, newName, StringComparison.Ordinal))
            {
                var snap = FetchSnapshotOnPool(projectArg);
                var (wb, _) = FindQueryInSnapshot(snap, projectArg, queryName);
                if (wb is not null)
                {
                    var inputsJson = JsonSerializer.Serialize(
                        wb.Queries.Select(q => new PowerQueryFormulaInput(q.Name, q.Formula)).ToArray(),
                        PowerQueryJsonContext.Default.PowerQueryFormulaInputArray);
                    var script = $"window.xlidePowerQuery ? window.xlidePowerQuery.rewriteReferences({inputsJson}, {JsonString(queryName)}, {JsonString(newName)}) : null";
                    var (answered, _, rewriteJson, err) = RunPageScript(script, null, 8000);
                    if (answered && err is null && !string.IsNullOrWhiteSpace(rewriteJson) && rewriteJson != "null")
                    {
                        try
                        {
                            using var doc = JsonDocument.Parse(rewriteJson);
                            if (doc.RootElement.TryGetProperty("relatedUpdates", out var relEl))
                            {
                                var computed = JsonSerializer.Deserialize(
                                    relEl.GetRawText(),
                                    PowerQueryJsonContext.Default.PowerQueryRelatedUpdateArray);
                                if (computed is { Length: > 0 })
                                {
                                    var enriched = payload with { RelatedUpdates = computed };
                                    var enrichedJson = JsonSerializer.Serialize(
                                        enriched,
                                        PowerQueryJsonContext.Default.PowerQueryWriteBody);
                                    return CrossToHostWithBudget(
                                        "powerquery",
                                        TimeSpan.FromSeconds(5),
                                        () => HandlePowerQueryOnHost(args, enrichedJson));
                                }
                            }
                        }
                        catch
                        {
                            // Proceed with rename even if rewrite parsing failed.
                        }
                    }
                }
            }
        }

        return CrossToHostWithBudget("powerquery", TimeSpan.FromSeconds(5), () => HandlePowerQueryOnHost(args, body));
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
            "get" => HandlePowerQueryGetPool(args, onHostThread: true),
            "open" => HandlePowerQueryOpen(projectArg, nameArg),
            "close" => HandlePowerQueryClose(projectArg, nameArg),
            "create" => HandlePowerQueryCreate(projectArg, args, body),
            "update" => HandlePowerQueryUpdate(projectArg, nameArg, args, body),
            "delete" => HandlePowerQueryDelete(projectArg, nameArg, args, body),
            "load" => HandlePowerQueryLoad(projectArg, nameArg, args, body),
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

    private string HandlePowerQueryCreate(string? projectArg, IReadOnlyDictionary<string, string> args, string body)
    {
        var payload = ParseWritePayload(args, body);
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

            if (ParseOptionalBool(args, "open") == true)
            {
                OpenOrActivatePowerQueryTab(queryName, projectId);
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

    private string HandlePowerQueryUpdate(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body)
    {
        var payload = ParseWritePayload(args, body);
        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim() ?? string.Empty;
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
        var payload = ParseWritePayload(args, body);
        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "delete", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var deleteConnection = payload.DeleteConnection ?? false;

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
            MergeWorksheetListObjectRanges(book, map);
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery connections read skipped: {ex.Message}");
        }

        return map;
    }

    private static void MergeWorksheetListObjectRanges(
        DispatchObject book,
        Dictionary<string, PowerQueryConnectionReply> map)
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

                    try
                    {
                        using var qt = lo.GetObject("QueryTable");
                        if (qt is null)
                        {
                            continue;
                        }

                        string? queryName = null;
                        string? connName = null;
                        string? refreshDate = null;
                        var backgroundQuery = true;

                        try
                        {
                            using var wc = qt.GetObject("WorkbookConnection");
                            if (wc is not null)
                            {
                                connName = wc.GetString("Name");
                                queryName = TryExtractQueryNameFromConnection(wc, connName ?? string.Empty, out refreshDate, out backgroundQuery);
                            }
                        }
                        catch
                        {
                            // Fall back to QueryTable.Connection directly.
                        }

                        if (string.IsNullOrWhiteSpace(queryName))
                        {
                            var connText = qt.GetString("Connection") ?? string.Empty;
                            if (connText.Contains("Microsoft.Mashup.OleDb", StringComparison.OrdinalIgnoreCase))
                            {
                                queryName = ExtractConnectionStringProperty(connText, "Location");
                            }
                        }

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
                                rangeText = string.IsNullOrWhiteSpace(sheetName) ? addr : $"{sheetName}!{addr}";
                            }
                        }
                        catch
                        {
                            // Keep going even if Range cannot be formatted.
                        }

                        if (map.TryGetValue(queryName, out var existing))
                        {
                            var mergedRanges = rangeText is not null && !existing.Ranges.Contains(rangeText, StringComparer.OrdinalIgnoreCase)
                                ? [.. existing.Ranges, rangeText]
                                : existing.Ranges;
                            var target = existing.InModel ? "worksheetAndModel" : "worksheet";
                            map[queryName] = existing with
                            {
                                LoadTarget = target,
                                Ranges = mergedRanges,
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
                                backgroundQuery);
                        }
                    }
                    catch
                    {
                        // Non-query ListObjects throw when reading QueryTable; skip cleanly.
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Log.Verbose($"powerquery listobject scan skipped: {ex.Message}");
        }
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

    private string HandlePowerQueryLoad(
        string? projectArg,
        string? nameArg,
        IReadOnlyDictionary<string, string> args,
        string body)
    {
        var payload = ParseWritePayload(args, body);
        var queryName = (!string.IsNullOrWhiteSpace(nameArg) ? nameArg : payload.Name)?.Trim() ?? string.Empty;
        if (string.IsNullOrWhiteSpace(queryName))
        {
            return SerializeMutation(false, "load", projectArg, null, null, 0, null, "Query name is required.", null);
        }

        var target = (payload.Target ?? "worksheet").Trim().ToLowerInvariant();
        if (target != "worksheet" && target != "table" && target != "model" && target != "connectiononly")
        {
            return SerializeMutation(
                false,
                "load",
                projectArg,
                queryName,
                null,
                0,
                null,
                $"Unknown load target '{target}'. Use worksheet, model, or connectionOnly.",
                null);
        }

        var projectId = ResolveProjectIdForPowerQuery(projectArg);
        if (projectId is null)
        {
            return SerializeMutation(false, "load", projectArg, queryName, null, 0, null, "Workbook project was not found.", null);
        }

        var display = DisplayFromProjectId(projectId) ?? string.Empty;
        using var book = FindWorkbookWithRetry(display);
        if (book is null)
        {
            return SerializeMutation(false, "load", display, queryName, null, 0, null, $"Workbook '{display}' could not be reached in Excel.", null);
        }

        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return SerializeMutation(false, "load", display, queryName, null, 0, null, "This version of Excel does not expose Workbook.Queries.", null);
        }

        try
        {
            using var queries = book.GetObject("Queries");
            using var existingQuery = queries is not null ? FindQueryByName(queries, queryName) : null;
            if (existingQuery is null)
            {
                return SerializeMutation(false, "load", display, queryName, null, 0, null, $"Query '{queryName}' was not found in '{display}'.", null);
            }

            var canonicalName = existingQuery.GetString("Name") ?? queryName;
            var locationValue = canonicalName.Contains(';') || canonicalName.Contains('"')
                ? "\"" + canonicalName.Replace("\"", "\"\"") + "\""
                : canonicalName;
            var connStr = $"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={locationValue};Extended Properties=\"\"";
            var cmdSql = $"SELECT * FROM [{canonicalName.Replace("]", "]]")}]";

            if (target == "connectiononly")
            {
                var removedTables = DeleteQueryBackedListObjects(book, canonicalName);
                TryDeleteMatchingConnection(book, canonicalName);
                BumpPowerQueryStamp();
                var state = GatherPowerQuerySnapshot(null);
                return SerializeMutation(
                    true,
                    "load",
                    display,
                    canonicalName,
                    null,
                    removedTables,
                    removedTables > 0
                        ? $"Switched '{canonicalName}' to connectionOnly (removed {removedTables} worksheet table{(removedTables == 1 ? "" : "s")})."
                        : $"Switched '{canonicalName}' to connectionOnly.",
                    null,
                    state);
            }

            if (target == "model")
            {
                using var connections = book.GetObject("Connections");
                if (connections is null)
                {
                    return SerializeMutation(false, "load", display, canonicalName, null, 0, null, "Workbook.Connections returned null.", null);
                }

                TryDeleteMatchingConnection(book, canonicalName);
                using var added = connections.CallAddModelConnection(
                    $"Query - {canonicalName}",
                    $"Connection to the '{canonicalName}' query in the workbook.",
                    connStr,
                    cmdSql,
                    2,
                    true,
                    false);
                added?.Invoke("Refresh");
                BumpPowerQueryStamp();
                var state = GatherPowerQuerySnapshot(null);
                return SerializeMutation(true, "load", display, canonicalName, null, 0, $"Loaded '{canonicalName}' to the Data Model.", null, state);
            }

            // target == "worksheet" | "table"
            var requestedSheet = payload.Sheet?.Trim();
            var requestedCell = string.IsNullOrWhiteSpace(payload.Cell) ? "A1" : payload.Cell.Trim();
            var requestedTable = payload.TableName?.Trim();

            using var sheet = FindOrCreateWorksheet(book, requestedSheet, out var sheetName);
            if (sheet is null)
            {
                return SerializeMutation(false, "load", display, canonicalName, null, 0, null, "Could not resolve or create destination worksheet.", null);
            }

            using var destRange = sheet.CallObject("Range", requestedCell);
            if (destRange is null)
            {
                return SerializeMutation(false, "load", display, canonicalName, null, 0, null, $"Invalid destination cell '{requestedCell}'.", null);
            }

            using var listObjects = sheet.GetObject("ListObjects");
            if (listObjects is null)
            {
                return SerializeMutation(false, "load", display, canonicalName, null, 0, null, "Worksheet.ListObjects returned null.", null);
            }

            using var listObj = listObjects.CallAddExternalListObject(0, connStr, 1, destRange);
            if (listObj is null)
            {
                return SerializeMutation(false, "load", display, canonicalName, null, 0, null, "ListObjects.Add returned null.", null);
            }

            if (!string.IsNullOrWhiteSpace(requestedTable))
            {
                listObj.SetString("Name", requestedTable);
            }

            using var qt = listObj.GetObject("QueryTable");
            if (qt is not null)
            {
                qt.SetInt32("CommandType", 2); // xlCmdSql
                qt.SetString("CommandText", cmdSql);
                qt.SetBool("BackgroundQuery", false);
                qt.Invoke("Refresh", false);
            }

            BumpPowerQueryStamp();
            var snapAfter = GatherPowerQuerySnapshot(null);
            return SerializeMutation(
                true,
                "load",
                display,
                canonicalName,
                null,
                0,
                $"Loaded '{canonicalName}' to worksheet '{sheetName}' at {requestedCell}.",
                null,
                snapAfter);
        }
        catch (Exception ex)
        {
            Log.Error($"powerquery load '{queryName}' ({target}) failed: {ex.Message}");
            return SerializeMutation(false, "load", display, queryName, null, 0, null, ex.Message, null);
        }
    }

    private static DispatchObject? FindOrCreateWorksheet(DispatchObject book, string? requestedSheet, out string sheetName)
    {
        sheetName = string.Empty;
        using var sheets = book.GetObject("Worksheets");
        if (sheets is null)
        {
            return null;
        }

        if (!string.IsNullOrWhiteSpace(requestedSheet))
        {
            var count = sheets.GetInt32("Count");
            for (var i = 1; i <= count; i++)
            {
                var candidate = sheets.GetItem(i);
                if (candidate is null)
                {
                    continue;
                }

                var transferred = false;
                try
                {
                    var name = candidate.GetString("Name") ?? string.Empty;
                    if (string.Equals(name, requestedSheet, StringComparison.OrdinalIgnoreCase))
                    {
                        sheetName = name;
                        transferred = true;
                        return candidate;
                    }
                }
                finally
                {
                    if (!transferred)
                    {
                        candidate.Dispose();
                    }
                }
            }
        }

        var added = sheets.CallObject("Add");
        if (added is null)
        {
            return null;
        }

        if (!string.IsNullOrWhiteSpace(requestedSheet))
        {
            try
            {
                added.SetString("Name", requestedSheet);
            }
            catch
            {
                // Keep Excel's default generated sheet name if requested name is invalid/taken.
            }
        }

        sheetName = added.GetString("Name") ?? requestedSheet ?? "Sheet";
        return added;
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

                    try
                    {
                        using var qt = lo.GetObject("QueryTable");
                        if (qt is null)
                        {
                            continue;
                        }

                        var matches = false;
                        using var wc = qt.GetObject("WorkbookConnection");
                        if (wc is not null)
                        {
                            var wcName = wc.GetString("Name") ?? string.Empty;
                            var matched = TryExtractQueryNameFromConnection(wc, wcName, out _, out _);
                            matches = string.Equals(matched, queryName, StringComparison.OrdinalIgnoreCase);
                        }

                        if (!matches)
                        {
                            var connText = qt.GetString("Connection") ?? string.Empty;
                            var extracted = ExtractConnectionStringProperty(connText, "Location");
                            matches = string.Equals(extracted, queryName, StringComparison.OrdinalIgnoreCase);
                        }

                        if (matches)
                        {
                            lo.Invoke("Delete");
                            removed++;
                        }
                    }
                    catch
                    {
                        // Non-query ListObjects throw when reading QueryTable; skip cleanly.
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

        return raw.Trim().ToLowerInvariant() switch
        {
            "1" or "true" or "yes" or "on" => true,
            "0" or "false" or "no" or "off" => false,
            _ => null,
        };
    }

    private static PowerQueryWriteBody ParseWritePayload(IReadOnlyDictionary<string, string> args, string body)
    {
        var parsed = ParseWriteBody(body);
        var trimmed = body.TrimStart();
        var rawFormula = parsed is null && !string.IsNullOrWhiteSpace(body) && !trimmed.StartsWith('{')
            ? body
            : null;

        args.TryGetValue("name", out var qName);
        args.TryGetValue("newName", out var qNewName);
        args.TryGetValue("description", out var qDesc);
        args.TryGetValue("target", out var qTarget);
        args.TryGetValue("sheet", out var qSheet);
        args.TryGetValue("cell", out var qCell);
        args.TryGetValue("tableName", out var qTable);

        return new PowerQueryWriteBody(
            Name: parsed?.Name ?? qName,
            NewName: parsed?.NewName ?? qNewName,
            Formula: parsed?.Formula ?? rawFormula,
            Description: parsed?.Description ?? qDesc,
            DeleteConnection: parsed?.DeleteConnection ?? ParseOptionalBool(args, "deleteConnection"),
            RewriteReferences: parsed?.RewriteReferences ?? ParseOptionalBool(args, "rewriteReferences"),
            RelatedUpdates: parsed?.RelatedUpdates,
            Target: parsed?.Target ?? qTarget,
            Sheet: parsed?.Sheet ?? qSheet,
            Cell: parsed?.Cell ?? qCell,
            TableName: parsed?.TableName ?? qTable);
    }

    private static PowerQueryWriteBody? ParseWriteBody(string body)
    {
        if (string.IsNullOrWhiteSpace(body) || !body.TrimStart().StartsWith('{'))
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
