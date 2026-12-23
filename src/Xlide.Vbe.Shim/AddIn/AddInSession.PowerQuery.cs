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
    private const string PowerQueryFace = "pq";

    /// <summary>Open Power Query code tabs on the strip, keyed by ProjectId + QueryName.</summary>
    private readonly List<PowerQueryTab> _pqTabs = [];

    /// <summary>The Power Query tab holding the active slot, when one is.</summary>
    private PowerQueryTab? _activePqTab;

    /// <summary>True while the Power Query modal workbench is open in the UI so Ctrl+S applies modal drafts.</summary>
    private bool _pqModalOpen;

    /// <summary>True while the UI holds at least one unapplied Power Query draft (even if no PQ tab is open).</summary>
    private bool _pqHasDirtyDrafts;

    /// <summary>Monotonic stamp bumped on Power Query mutations for lightweight UI invalidation.</summary>
    private int _pqStamp;

    private readonly record struct PowerQueryTab(string QueryName, string ProjectId);

    private readonly record struct HostCrossingResult<T>(bool Ok, T? Value, string? Refusal);

    private static readonly HashSet<string> KnownWriteBodyKeys =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "name",
        "newName",
        "formula",
        "description",
        "deleteConnection",
        "rewriteReferences",
        "relatedUpdates",
        "target",
        "sheet",
        "cell",
        "tableName",
        "step",
        "maxRows",
        "maxColumns",
        "mode",
        "drillPath",
        "fastCombine",
        "queries",
        "graph"
    ];

    private static bool IsPowerQueryFace(string? face) => string.Equals(face, PowerQueryFace, StringComparison.Ordinal);

    private static bool SamePowerQueryTab(PowerQueryTab tab, string queryName, string projectId) =>
        string.Equals(tab.QueryName, queryName, StringComparison.OrdinalIgnoreCase)
            && string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase);

    private void OpenOrActivatePowerQueryTab(string queryName, string projectId, bool publish = true)
    {
        var index = _pqTabs.FindIndex(tab => SamePowerQueryTab(tab, queryName, projectId));

        if (index < 0)
        {
            _pqTabs.Add(new PowerQueryTab(queryName, projectId));
            index = _pqTabs.Count - 1;
        }

        // Sync _lastNativeActive before publishing so PublishModulesCore does not mistake a
        // previously shown native module for a fresh native switch and wipe _activePqTab.
        _lastNativeActive = (_editorSurface?.Module, _shownProject);
        _activeDesignerTab = null;
        _activeHistoryTab = null;
        _activePqTab = _pqTabs[index];

        if (publish)
        {
            PublishModules();
        }

        if (_frameVisible)
        {
            _editorSurface?.Focus();
        }
    }

    private void ActivatePowerQueryTab(string queryName, string? projectDisplay)
    {
        string? projectId;

        if (!string.IsNullOrWhiteSpace(projectDisplay))
        {
            projectId = ResolveProjectIdForPowerQuery(projectDisplay);

            if (projectId is null)
            {
                return;
            }
        }

        else
        {
            projectId = ResolveProjectIdForPowerQuery(null) ?? _shownProject;

            if (string.IsNullOrEmpty(projectId))
            {
                return;
            }
        }

        // Skip synchronous Excel COM verification when switching to a tab already open in _pqTabs.
        var alreadyOpen = _pqTabs.Any(tab => SamePowerQueryTab(tab, queryName, projectId));
        var display = DisplayFromProjectId(projectId);

        if (
            !alreadyOpen
            && !string.IsNullOrWhiteSpace(display)
            && string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase)
        )
        {
            try
            {
                using var book = FindWorkbookWithRetry(display);

                if (book is not null && book.GetDispId("Queries") != DispId.Unknown)
                {
                    using var queries = book.GetObject("Queries");
                    using var existing = queries is not null ? FindQueryByName(queries, queryName) : null;

                    if (existing is null)
                    {
                        ClosePowerQueryTab(queryName, display);
                        return;
                    }

                    queryName = existing.GetString("Name") ?? queryName;
                }
            }

            catch
            {
                // Proceed if Excel is momentarily unavailable.
            }
        }

        OpenOrActivatePowerQueryTab(queryName, projectId);
    }

    private bool ClosePowerQueryTab(string queryName, string? projectDisplay, bool publish = true)
    {
        string? projectId = null;

        if (!string.IsNullOrWhiteSpace(projectDisplay))
        {
            projectId = ResolveProjectIdForPowerQuery(projectDisplay);

            if (projectId is null)
            {
                // An explicit project filter that matches nothing must never wildcard-close other workbooks.
                return false;
            }
        }

        var removed = _pqTabs.RemoveAll(
            tab => string.Equals(tab.QueryName, queryName, StringComparison.OrdinalIgnoreCase)
                && (projectId is null || string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
        );

        if (
            _activePqTab is { } shown
            && string.Equals(shown.QueryName, queryName, StringComparison.OrdinalIgnoreCase)
            && (projectId is null || string.Equals(shown.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
        )
        {
            _activePqTab = null;
        }

        if (removed > 0 && publish)
        {
            PublishModules();
        }

        return removed > 0;
    }

    private bool RenamePowerQueryTab(string oldName, string newName, string projectId, bool publish = true)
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

        // Deduplicate in case a tab with the target name already existed.
        if (changed && _pqTabs.Count > 1)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (var i = 0; i < _pqTabs.Count;)
            {
                var key = $"{_pqTabs[i].ProjectId}\0{_pqTabs[i].QueryName}";

                if (!seen.Add(key))
                {
                    _pqTabs.RemoveAt(i);
                }

                else
                {
                    i++;
                }
            }
        }

        if (_activePqTab is { } shown && SamePowerQueryTab(shown, oldName, projectId))
        {
            _activePqTab = shown with { QueryName = newName };
            changed = true;
        }

        if (changed && publish)
        {
            PublishModules();
        }

        return changed;
    }

    private string? ResolveProjectIdForPowerQuery(string? asked)
    {
        if (!string.IsNullOrWhiteSpace(asked))
        {
            var trimmed = asked.Trim();

            if (_projectNames.ContainsKey(trimmed))
            {
                return trimmed;
            }

            foreach (var (id, name) in _projectNames)
            {
                if (
                    string.Equals(name, trimmed, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(DisplayFromProjectId(id), trimmed, StringComparison.OrdinalIgnoreCase)
                )
                {
                    return id;
                }
            }

            return null;
        }

        if (!string.IsNullOrWhiteSpace(_shownProject) && _projectNames.ContainsKey(_shownProject))
        {
            var shownDisplay = DisplayFromProjectId(_shownProject);

            if (!string.IsNullOrWhiteSpace(shownDisplay) && !IsProjectIgnored(_shownProject, shownDisplay))
            {
                return _shownProject;
            }
        }

        // Prefer Excel's ActiveWorkbook when running on the host thread.
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            try
            {
                _hostApp ??= HostApplication.Find();

                if (_hostApp is not null)
                {
                    using var activeBook = _hostApp.GetObject("ActiveWorkbook");
                    var activeName = activeBook?.GetString("Name");

                    if (!string.IsNullOrWhiteSpace(activeName))
                    {
                        foreach (var id in _projectNames.Keys)
                        {
                            var disp = DisplayFromProjectId(id);

                            if (
                                string.Equals(disp, activeName, StringComparison.OrdinalIgnoreCase)
                                && !IsProjectIgnored(id, disp)
                            )
                            {
                                return id;
                            }
                        }
                    }
                }
            }

            catch
            {
                // Fall through to deterministic non-addin selection.
            }
        }

        string? fallbackAny = null;

        foreach (var id in _projectNames.Keys.OrderBy(static k => k, StringComparer.OrdinalIgnoreCase))
        {
            var disp = DisplayFromProjectId(id);

            if (string.IsNullOrWhiteSpace(disp) || IsProjectIgnored(id, disp))
            {
                continue;
            }

            fallbackAny ??= id;

            if (
                !disp.EndsWith(".xlam", StringComparison.OrdinalIgnoreCase)
                && !disp.EndsWith(".xla", StringComparison.OrdinalIgnoreCase)
            )
            {
                return id;
            }
        }

        return fallbackAny ?? _projectNames.Keys.FirstOrDefault();
    }

    private int AdvancePowerQueryStamp() => Interlocked.Increment(ref _pqStamp);

    private bool _pqOriginatingFromPage;
    private bool _pqPendingPublishModules;
    private bool _pqBlockingOpInFlight;

    private void BroadcastPowerQueryStamp(int stamp)
    {
        // When the page originated the mutation, SendPowerQueryResult already carries the fresh
        // snapshot and new stamp; skip the redundant stamp broadcast so the page doesn't re-fetch.
        if (!_pqOriginatingFromPage)
        {
            _editorSurface?.SendPowerQueryStamp(stamp);
        }
    }

    private void QueueOrPublishModulesForPq()
    {
        if (_pqOriginatingFromPage)
        {
            _pqPendingPublishModules = true;
        }

        else
        {
            PublishModules();
        }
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

        void ExecuteAndReply(IReadOnlyDictionary<string, string> callArgs)
        {
            string json;
            var publishAfter = false;

            try
            {
                json = HandlePowerQueryOnHost(callArgs, body, fromPage: true, out publishAfter);
            }

            catch (Exception ex)
            {
                Log.Error($"powerquery '{action}' failed on host: {ex.Message}");
                json = string.Equals(action, "preview", StringComparison.OrdinalIgnoreCase)
                    ? SerializePreviewRefusal(null, null, null, null, "auto", 0, false, ex.Message)
                    : SerializeMutation(false, action, null, null, null, 0, null, ex.Message, null);
            }

            _editorSurface?.SendPowerQueryResult(requestId, json);

            if (publishAfter)
            {
                PublishModules();
            }
        }

        // Engine-backed Power Query M static analysis runs on the engine quick lane off the host STA thread.
        if (string.Equals(action, "engineAnalyze", StringComparison.OrdinalIgnoreCase))
        {
            var payloadJson = string.IsNullOrWhiteSpace(body) ? "{}" : body;
            _ = Task.Run(async () =>
            {
                string replyJson;

                try
                {
                    if (_analysis?.Engine is not { } pqEngine)
                    {
                        replyJson = SerializeMutation(false, "engineAnalyze", null, null, null, 0, null, "The analysis engine is not running.", null);
                    }

                    else
                    {
                        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                        var result = await pqEngine
                            .PowerQueryAnalyzeRawJsonAsync(payloadJson, deadline.Token)
                            .ConfigureAwait(false);
                        replyJson = result is { } json ? json.GetRawText() : SerializeMutation(false, "engineAnalyze", null, null, null, 0, null, "The engine did not answer the Power Query analysis request.", null);
                    }
                }

                catch (Exception ex)
                {
                    Log.Error($"powerquery engineAnalyze failed: {ex.Message}");
                    replyJson = SerializeMutation(false, "engineAnalyze", null, null, null, 0, null, ex.Message, null);
                }

                surface.RunOnHostThread(() => _editorSurface?.SendPowerQueryResult(requestId, replyJson));
            });
            return;
        }

        // Refresh, RefreshAll, Load, and Preview can block Excel's STA thread or raise native
        // Excel modal dialogs (credentials, privacy levels, formula firewall). Never run them
        // inline inside WebMessageReceived, which would deadlock the WebView2 message pump.
        if (
            string.Equals(action, "refresh", StringComparison.OrdinalIgnoreCase)
            || string.Equals(action, "refreshAll", StringComparison.OrdinalIgnoreCase)
            || string.Equals(action, "load", StringComparison.OrdinalIgnoreCase)
            || string.Equals(action, "preview", StringComparison.OrdinalIgnoreCase)
        )
        {
            var argsCopy = new Dictionary<string, string>(args, StringComparer.OrdinalIgnoreCase);
            var queued = surface.RunOnHostThread(() => ExecuteAndReply(argsCopy));

            if (!queued)
            {
                var refusalJson = string.Equals(action, "preview", StringComparison.OrdinalIgnoreCase)
                    ? SerializePreviewRefusal(
                        null,
                        null,
                        null,
                        null,
                        "auto",
                        0,
                        false,
                        "Editor host thread is no longer accepting work."
                    )
                    : SerializeMutation(
                        false,
                        action,
                        null,
                        null,
                        null,
                        0,
                        null,
                        "Editor host thread is no longer accepting work.",
                        null
                    );
                surface.SendPowerQueryResult(requestId, refusalJson);
            }

            return;
        }

        ExecuteAndReply(args);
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

        // Upstream engine-backed Power Query M analysis (runs in xlide-engine.exe using pinned xlide_vscode).
        if (actionLower == "engineanalyze")
        {
            if (onHostThread)
            {
                return InsideDoorHttpOnlyRefusal(action);
            }

            return HandlePowerQueryEngineAnalyzePool(args, body);
        }

        // Pure M text analyze/outline/format when a formula body is provided directly
        // (even outside Excel or when name= is also passed for context).
        if (
            (actionLower == "analyze" || actionLower == "outline" || actionLower == "format")
            && !string.IsNullOrWhiteSpace(body)
            && !(actionLower == "format" && ParseOptionalBool(args, "apply") == true)
        )
        {
            if (onHostThread)
            {
                return InsideDoorHttpOnlyRefusal(action);
            }

            return actionLower switch
            {
                "analyze" => HandlePowerQueryAnalyzePool(args, body),
                "outline" => HandlePowerQueryOutlinePool(args, body),
                _ => HandlePowerQueryFormatPool(args, body)
            };
        }

        // Everything else touches Excel workbooks.
        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return NonExcelPowerQueryReply(args);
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
                    var openScript =
                        $"window.xlidePowerQuery ? (window.xlidePowerQuery.openModal({(string.IsNullOrWhiteSpace(modalProj) ? "undefined" : JsonString(modalProj.Trim()))}, {(string.IsNullOrWhiteSpace(modalName) ? "undefined" : JsonString(modalName.Trim()))}), {{ ok: true, action: \"open\", detail: \"Opened Power Query modal workbench.\" }}) : {{ ok: false, action: \"open\", refusal: \"Power Query UI is not ready.\" }}";
                    return RunPqPageJson("open", openScript);
                }

            case "close" when ParseOptionalBool(args, "modal") == true:
                {
                    if (onHostThread)
                    {
                        return InsideDoorHttpOnlyRefusal("close (modal=1)");
                    }

                    const string closeScript =
                        "window.xlidePowerQuery ? (window.xlidePowerQuery.closeModal(), { ok: true, action: \"close\", detail: \"Closed Power Query modal workbench.\" }) : { ok: false, action: \"close\", refusal: \"Power Query UI is not ready.\" }";
                    return RunPqPageJson("close", closeScript);
                }

            case "update":
                return HandlePowerQueryUpdatePool(args, body, onHostThread);

            case "preview":
                {
                    var (payload, parseError) = ParseWritePayloadStrict(args, body);
                    var mode = (payload.Mode ?? "auto")
                        .Trim()
                        .ToLowerInvariant();

                    if (parseError is not null)
                    {
                        return SerializePreviewRefusal(
                            null,
                            null,
                            payload.Name,
                            payload.Step,
                            mode,
                            0,
                            false,
                            parseError
                        );
                    }

                    if (onHostThread && mode != "loaded")
                    {
                        return InsideDoorHttpOnlyRefusal("preview (live evaluation)");
                    }

                    var budget = ResolveBudget(args, defaultSeconds: mode == "loaded" ? 10 : 30);
                    var previewRes = CrossToHostWithBudget(
                        "powerquery:preview",
                        budget,
                        () => HandlePowerQueryOnHost(args, body)
                    );

                    if (previewRes.Ok && previewRes.Value is not null)
                    {
                        return previewRes.Value;
                    }

                    return SerializePreviewRefusal(
                        args.TryGetValue("project", out var pProj) ? pProj : null,
                        null,
                        args.TryGetValue("name", out var pName) ? pName : payload.Name,
                        payload.Step,
                        mode,
                        (long)budget.TotalMilliseconds,
                        !string.IsNullOrWhiteSpace(payload.Formula),
                        previewRes.Refusal ?? "Power Query preview timed out."
                    );
                }

            case "load":
            case "refresh":
            case "refreshall":
                {
                    if (onHostThread)
                    {
                        return InsideDoorHttpOnlyRefusal(action);
                    }

                    var budget = ResolveBudget(args, defaultSeconds: 30);
                    return CrossToHostJson("powerquery", budget, () => HandlePowerQueryOnHost(args, body));
                }

            default:
                {
                    var budget = ResolveBudget(args, defaultSeconds: 5);
                    return CrossToHostJson("powerquery", budget, () => HandlePowerQueryOnHost(args, body));
                }
        }
    }

    private static TimeSpan ResolveBudget(Dictionary<string, string> args, int defaultSeconds)
    {
        if (
            args.TryGetValue("waitMs", out var raw)
            && int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var ms)
        )
        {
            return TimeSpan.FromMilliseconds(Math.Clamp(ms, 1000, 120_000));
        }

        return TimeSpan.FromSeconds(defaultSeconds);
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
            null
        );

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
                null
            );
        }

        // Normalize bare {"error": "..."} payloads into structured refusal replies.
        try
        {
            using var doc = JsonDocument.Parse(result);

            if (
                doc.RootElement.ValueKind == JsonValueKind.Object
                && !doc.RootElement.TryGetProperty("ok", out _)
                && doc.RootElement.TryGetProperty("error", out var errProp)
                && errProp.ValueKind == JsonValueKind.String
            )
            {
                return SerializeMutation(
                    false,
                    action,
                    null,
                    null,
                    null,
                    0,
                    null,
                    errProp.GetString() ?? $"Power Query page service failed for '{action}'.",
                    null
                );
            }
        }

        catch
        {
            // Non-JSON or already structured.
        }

        return result;
    }

    private HostCrossingResult<PowerQueryListReply> FetchSnapshotOnPool(string? projectArg) =>
        CrossToHostWithBudget("powerquery", TimeSpan.FromSeconds(5), () => GatherPowerQuerySnapshot(projectArg));

    private sealed record LightweightWorkbookFormulas(
        string ProjectId,
        string Display,
        PowerQueryFormulaInput[] Queries,
        string? Refusal
    );

    private HostCrossingResult<LightweightWorkbookFormulas> FetchLightweightFormulasOnPool(
        string? projectArg,
        string? queryNameHint = null,
        bool namesOnly = false
    ) =>
        CrossToHostWithBudget(
            "powerquery",
            TimeSpan.FromSeconds(5),
            () => GatherLightweightWorkbookFormulas(projectArg, queryNameHint, namesOnly)
        );

    private LightweightWorkbookFormulas GatherLightweightWorkbookFormulas(
        string? projectArg,
        string? queryNameHint,
        bool namesOnly = false
    )
    {
        var explicitProject = !string.IsNullOrWhiteSpace(projectArg);

        if (explicitProject)
        {
            var projectId = ResolveProjectIdForPowerQuery(projectArg);

            if (projectId is null)
            {
                return new LightweightWorkbookFormulas(
                    string.Empty,
                    projectArg!.Trim(),
                    [],
                    $"Workbook project '{projectArg.Trim()}' was not found."
                );
            }

            var display = DisplayFromProjectId(projectId) ?? string.Empty;
            using var book = FindWorkbookWithRetry(display);

            if (book is null)
            {
                return new LightweightWorkbookFormulas(
                    projectId,
                    display,
                    [],
                    $"Workbook '{display}' could not be reached in Excel."
                );
            }

            return new LightweightWorkbookFormulas(
                projectId,
                display,
                ReadWorkbookQueryFormulasOnly(book, namesOnly),
                null
            );
        }

        var openBooks = SnapshotOpenWorkbooks();

        try
        {
            var orderedIds = GetOrderedPowerQueryProjectIds(null);
            LightweightWorkbookFormulas? firstValid = null;

            foreach (var projectId in orderedIds)
            {
                var display = DisplayFromProjectId(projectId);

                if (string.IsNullOrWhiteSpace(display) || IsProjectIgnored(projectId, display))
                {
                    continue;
                }

                if (!openBooks.TryGetValue(display, out var book))
                {
                    continue;
                }

                var formulas = ReadWorkbookQueryFormulasOnly(book, namesOnly);
                var entry = new LightweightWorkbookFormulas(projectId, display, formulas, null);
                firstValid ??= entry;

                if (
                    !string.IsNullOrWhiteSpace(queryNameHint)
                    && formulas.Any(
                        f => string.Equals(f.Name, queryNameHint.Trim(), StringComparison.OrdinalIgnoreCase)
                    )
                )
                {
                    return entry;
                }

                if (string.IsNullOrWhiteSpace(queryNameHint))
                {
                    return entry;
                }
            }

            return firstValid
                ?? new LightweightWorkbookFormulas(string.Empty, string.Empty, [], "No open Excel workbook was found.");
        }

        finally
        {
            DisposeWorkbookMap(openBooks);
        }
    }

    private static PowerQueryFormulaInput[] ReadWorkbookQueryFormulasOnly(DispatchObject book, bool namesOnly = false)
    {
        if (book.GetDispId("Queries") == DispId.Unknown)
        {
            return [];
        }

        var list = new List<PowerQueryFormulaInput>();

        try
        {
            using var queries = book.GetObject("Queries");

            if (queries is null)
            {
                return [];
            }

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

                var formula = namesOnly ? string.Empty : (query.GetString("Formula") ?? string.Empty);
                list.Add(new PowerQueryFormulaInput(name, formula));
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"powerquery lightweight read skipped: {ex.Message}");
        }

        return [.. list];
    }

    private static bool IsTransientPreviewQueryName(string name) =>
        name.StartsWith("__xlide_prev_", StringComparison.OrdinalIgnoreCase);

    private static (PowerQueryWorkbookReply? Workbook, PowerQueryItemReply? Query) FindQueryInSnapshot(
        PowerQueryListReply? snap,
        string? projectArg,
        string? nameArg
    )
    {
        if (snap is null || snap.Workbooks is null || snap.Workbooks.Length == 0)
        {
            return (null, null);
        }

        var trimmedProject = projectArg?.Trim();
        var trimmedName = nameArg?.Trim();

        if (!string.IsNullOrWhiteSpace(trimmedProject))
        {
            var wb = snap.Workbooks.FirstOrDefault(
                w => string.Equals(w.Display, trimmedProject, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(w.ProjectId, trimmedProject, StringComparison.OrdinalIgnoreCase)
            );

            if (wb is null)
            {
                // Never silently fall back to an unrelated workbook when project= was explicitly supplied.
                return (null, null);
            }

            var q = string.IsNullOrWhiteSpace(trimmedName)
                ? null
                : wb.Queries.FirstOrDefault(
                    item => string.Equals(item.Name, trimmedName, StringComparison.OrdinalIgnoreCase)
                );
            return (wb, q);
        }

        if (!string.IsNullOrWhiteSpace(trimmedName))
        {
            foreach (var candidate in snap.Workbooks)
            {
                var q = candidate.Queries.FirstOrDefault(
                    item => string.Equals(item.Name, trimmedName, StringComparison.OrdinalIgnoreCase)
                );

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
                new PowerQueryGetReply(
                    false,
                    projectArg,
                    null,
                    null,
                    null,
                    null,
                    null,
                    "Query name is required (pass name=<query>)."
                ),
                PowerQueryJsonContext.Default.PowerQueryGetReply
            );
        }

        var includeAnalysis = ParseOptionalBool(args, "includeAnalysis") ?? !onHostThread;

        if (includeAnalysis && onHostThread)
        {
            includeAnalysis = false;
        }

        PowerQueryListReply? snap;
        string? snapRefusal = null;

        if (onHostThread)
        {
            snap = GatherPowerQuerySnapshot(projectArg);
            snapRefusal = snap.Refusal;
        }

        else
        {
            var fetched = FetchSnapshotOnPool(projectArg);
            snap = fetched.Value;
            snapRefusal = fetched.Refusal ?? snap?.Refusal;
        }

        var (wb, query) = FindQueryInSnapshot(snap, projectArg, queryName);

        if (wb is null)
        {
            return JsonSerializer.Serialize(
                new PowerQueryGetReply(
                    false,
                    projectArg,
                    null,
                    null,
                    null,
                    null,
                    null,
                    snapRefusal ?? "Workbook project was not found."
                ),
                PowerQueryJsonContext.Default.PowerQueryGetReply
            );
        }

        if (query is null)
        {
            return JsonSerializer.Serialize(
                new PowerQueryGetReply(
                    false,
                    wb.Display,
                    wb.ProjectId,
                    null,
                    null,
                    null,
                    null,
                    $"Query '{queryName}' was not found in '{wb.Display}'."
                ),
                PowerQueryJsonContext.Default.PowerQueryGetReply
            );
        }

        var group = !string.IsNullOrWhiteSpace(query.GroupId)
            ? wb.Groups.FirstOrDefault(g => string.Equals(g.Id, query.GroupId, StringComparison.OrdinalIgnoreCase))
            : null;

        JsonElement? analysisEl = null;
        JsonElement? lineageEl = null;

        if (includeAnalysis)
        {
            var upstreamDiagnosticsRawJson = "[]";
            var upstreamCyclesRawJson = "[]";

            if (_analysis?.Engine is { } pqEngine)
            {
                try
                {
                    using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                    var enginePayload = BuildSingleQueryAnalyzePayload(query.Formula);
                    var upstream = pqEngine
                        .PowerQueryAnalyzeRawJsonAsync(enginePayload, deadline.Token)
                        .GetAwaiter()
                        .GetResult();

                    if (upstream is { ValueKind: JsonValueKind.Object } upstreamObj)
                    {
                        if (
                            upstreamObj.TryGetProperty("diagnostics", out var diagProp)
                            && diagProp.ValueKind == JsonValueKind.Array
                        )
                        {
                            upstreamDiagnosticsRawJson = diagProp.GetRawText();
                        }

                        if (
                            upstreamObj.TryGetProperty("cycles", out var cyclesProp)
                            && cyclesProp.ValueKind == JsonValueKind.Array
                        )
                        {
                            upstreamCyclesRawJson = cyclesProp.GetRawText();
                        }
                    }
                }

                catch (Exception ex)
                {
                    Log.Verbose($"powerquery get upstream analysis skipped for '{query.Name}': {ex.Message}");
                }
            }

            var inputsJson = JsonSerializer.Serialize(
                [.. wb.Queries.Select(q => new PowerQueryFormulaInput(q.Name, q.Formula))],
                PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
            );
            var script = "window.xlidePowerQuery ? (function() { "
                + $"var lin = window.xlidePowerQuery.lineage({inputsJson}, {JsonString(query.Name)}); "
                + $"var upCycles = {upstreamCyclesRawJson}; "
                + "var cyc = Array.isArray(upCycles) && upCycles.length > 0 ? upCycles : (lin && Array.isArray(lin.cycles) ? lin.cycles : []); "
                + $"return {{ analysis: window.xlidePowerQuery.analyzeFromUpstream({JsonString(query.Formula)}, {upstreamDiagnosticsRawJson}, cyc, {JsonString(query.Name)}), lineage: lin }}; "
                + "})() : null";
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
            PowerQueryJsonContext.Default.PowerQueryGetReply
        );
    }

    private string HandlePowerQueryCatalogPool(Dictionary<string, string> args)
    {
        args.TryGetValue("name", out var name);
        args.TryGetValue("namespace", out var ns);
        args.TryGetValue("prefix", out var prefix);
        args.TryGetValue("search", out var search);
        args.TryGetValue("kind", out var kind);
        var limit = args.TryGetValue("limit", out var limRaw)
            && int.TryParse(limRaw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
            ? parsed
            : 80;

        var script =
            $"window.xlidePowerQuery ? window.xlidePowerQuery.catalog({{ name: {JsonString(name?.Trim() ?? string.Empty)}, namespace: {JsonString(ns?.Trim() ?? string.Empty)}, prefix: {JsonString(prefix?.Trim() ?? string.Empty)}, search: {JsonString(search?.Trim() ?? string.Empty)}, kind: {JsonString(kind?.Trim() ?? string.Empty)}, limit: {limit} }}) : {{ ok: false, refusal: \"Power Query catalog is not loaded on the editor page.\" }}";
        return RunPqPageJson("catalog", script);
    }

    private string HandlePowerQueryEngineAnalyzePool(
        Dictionary<string, string> args,
        string body,
        string actionName = "engineAnalyze"
    )
    {
        if (_analysis?.Engine is not { } pqEngine)
        {
            return SerializeMutation(
                false,
                actionName,
                null,
                null,
                null,
                0,
                null,
                "The analysis engine is not running.",
                null
            );
        }

        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();
        string? formula = null;
        string? rawObjectBody = null;
        var hasBody = !string.IsNullOrWhiteSpace(body);

        PowerQueryFormulaInput[]? workbookQueries = null;

        if (hasBody)
        {
            var trimmedBody = body.Trim();

            if (trimmedBody.StartsWith('{'))
            {
                try
                {
                    using var doc = JsonDocument.Parse(trimmedBody);

                    if (
                        doc.RootElement.ValueKind == JsonValueKind.Object
                        && (doc.RootElement.TryGetProperty("queries", out _)
                            || doc.RootElement.TryGetProperty("graph", out _))
                    )
                    {
                        rawObjectBody = trimmedBody;
                    }
                }

                catch
                {
                    // Fall through to strict parser below for a clear syntax refusal.
                }
            }
        }

        if (rawObjectBody is null)
        {
            var (payload, payloadErr) = ParseWritePayloadStrict(args, body);

            if (payloadErr is not null)
            {
                return SerializeMutation(false, actionName, projectArg, trimmedName, null, 0, null, payloadErr, null);
            }

            trimmedName = payload.Name?.Trim();
            formula = payload.Formula;
        }

        if (rawObjectBody is null && formula is null && !string.IsNullOrWhiteSpace(trimmedName))
        {
            if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
            {
                return SerializeMutation(
                    false,
                    actionName,
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    "Workbook Power Query lookup requires Excel.",
                    null
                );
            }

            var fetched = FetchLightweightFormulasOnPool(projectArg, trimmedName);
            workbookQueries = fetched.Value?.Queries;
            var found = workbookQueries?.FirstOrDefault(
                q => string.Equals(q.Name, trimmedName, StringComparison.OrdinalIgnoreCase)
            );

            if (found is null)
            {
                return SerializeMutation(
                    false,
                    actionName,
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    fetched.Refusal ?? fetched.Value?.Refusal ?? $"Query '{trimmedName}' was not found.",
                    null
                );
            }

            formula = found.Formula;
            trimmedName = found.Name;
        }

        if (rawObjectBody is null && string.IsNullOrWhiteSpace(formula))
        {
            return SerializeMutation(
                false,
                actionName,
                projectArg,
                trimmedName,
                null,
                0,
                null,
                "Pass name=<query> or POST an M formula body to analyze.",
                null
            );
        }

        try
        {
            using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
            var result = rawObjectBody is not null
                ? pqEngine
                    .PowerQueryAnalyzeRawJsonAsync(rawObjectBody, deadline.Token)
                    .GetAwaiter()
                    .GetResult()
                : pqEngine
                    .PowerQueryAnalyzeAsync(formula!, deadline.Token)
                    .GetAwaiter()
                    .GetResult();

            if (result is not { } json)
            {
                return SerializeMutation(
                    false,
                    actionName,
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    "The engine did not answer the Power Query analysis request.",
                    null
                );
            }

            if (
                rawObjectBody is null
                    && !string.IsNullOrWhiteSpace(trimmedName)
                    && workbookQueries is { Length: > 0 } wbQueries
                    && (wbQueries.Length > 1 || formula!.Contains(trimmedName, StringComparison.OrdinalIgnoreCase))
                    && json.ValueKind == JsonValueKind.Object
            )
            {
                var mergedWithCycles = TryMergeWorkbookCyclesIntoAnalysis(json, formula!, trimmedName, wbQueries);

                if (mergedWithCycles is not null)
                {
                    return mergedWithCycles;
                }
            }

            var raw = json.GetRawText();
            // Preserve the standard HTTP API contract (`ok: true`) on success payloads.
            return raw.StartsWith('{') ? "{\"ok\":true," + raw[1..] : raw;
        }

        catch (Exception ex)
        {
            Log.Error($"powerquery {actionName} failed: {ex.Message}");
            return SerializeMutation(false, actionName, projectArg, trimmedName, null, 0, null, ex.Message, null);
        }
    }

    private static string BuildSingleQueryAnalyzePayload(string formula)
    {
        var buffer = new System.Buffers.ArrayBufferWriter<byte>(formula.Length + 32);

        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            writer.WriteString("formula", formula);
            writer.WriteEndObject();
        }

        return System.Text.Encoding.UTF8.GetString(buffer.WrittenSpan);
    }

    private string? TryMergeWorkbookCyclesIntoAnalysis(
        JsonElement upstreamJson,
        string formula,
        string queryName,
        PowerQueryFormulaInput[] wbQueries
    )
    {
        if (
            upstreamJson.TryGetProperty("cycles", out var existingCycles)
            && existingCycles.ValueKind == JsonValueKind.Array
            && existingCycles.GetArrayLength() > 0
        )
        {
            return null;
        }

        var upstreamDiagnosticsRaw = upstreamJson.TryGetProperty("diagnostics", out var diagProp)
            && diagProp.ValueKind == JsonValueKind.Array
            ? diagProp.GetRawText()
            : "[]";

        var inputsJson = JsonSerializer.Serialize(wbQueries, PowerQueryJsonContext.Default.PowerQueryFormulaInputArray);
        var script = "window.xlidePowerQuery ? (function() { "
            + $"var lin = window.xlidePowerQuery.lineage({inputsJson}, {JsonString(queryName)}); "
            + "var cyc = lin && Array.isArray(lin.cycles) ? lin.cycles : []; "
            + "if (cyc.length === 0) return null; "
            + $"var merged = window.xlidePowerQuery.analyzeFromUpstream({JsonString(formula)}, {upstreamDiagnosticsRaw}, cyc, {JsonString(queryName)}); "
            + "return { cycles: cyc, merged: merged }; "
            + "})() : null";

        var (answered, _, pageJson, err) = RunPageScript(script, null, 8000);

        if (!answered || err is not null || string.IsNullOrWhiteSpace(pageJson) || pageJson == "null")
        {
            return null;
        }

        try
        {
            using var doc = JsonDocument.Parse(pageJson);
            var root = doc.RootElement;

            if (
                root.ValueKind != JsonValueKind.Object
                || !root.TryGetProperty("cycles", out var cycEl)
                || cycEl.ValueKind != JsonValueKind.Array
                || cycEl.GetArrayLength() == 0
            )
            {
                return null;
            }

            var hasMerged = root.TryGetProperty("merged", out var mergedEl)
                && mergedEl.ValueKind == JsonValueKind.Object;
            var buffer = new System.Buffers.ArrayBufferWriter<byte>(pageJson.Length + 256);

            using (var writer = new Utf8JsonWriter(buffer))
            {
                writer.WriteStartObject();
                writer.WriteBoolean("ok", true);

                var wroteCycles = false;
                var wroteDiagnostics = false;
                var wroteErrors = false;
                var wroteWarnings = false;
                var wroteInfos = false;

                foreach (var prop in upstreamJson.EnumerateObject())
                {
                    if (string.Equals(prop.Name, "ok", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    if (string.Equals(prop.Name, "cycles", StringComparison.Ordinal))
                    {
                        writer.WritePropertyName("cycles");
                        cycEl.WriteTo(writer);
                        wroteCycles = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "diagnostics", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("diagnostics", out var mergedDiags)
                    )
                    {
                        writer.WritePropertyName("diagnostics");
                        mergedDiags.WriteTo(writer);
                        wroteDiagnostics = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "errorCount", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("errorCount", out var mergedErrs)
                    )
                    {
                        writer.WritePropertyName("errorCount");
                        mergedErrs.WriteTo(writer);
                        wroteErrors = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "warningCount", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("warningCount", out var mergedWarns)
                    )
                    {
                        writer.WritePropertyName("warningCount");
                        mergedWarns.WriteTo(writer);
                        wroteWarnings = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "infoCount", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("infoCount", out var mergedInfos)
                    )
                    {
                        writer.WritePropertyName("infoCount");
                        mergedInfos.WriteTo(writer);
                        wroteInfos = true;
                        continue;
                    }

                    prop.WriteTo(writer);
                }

                if (!wroteCycles)
                {
                    writer.WritePropertyName("cycles");
                    cycEl.WriteTo(writer);
                }

                if (hasMerged && !wroteDiagnostics && mergedEl.TryGetProperty("diagnostics", out var extraDiags))
                {
                    writer.WritePropertyName("diagnostics");
                    extraDiags.WriteTo(writer);
                }

                if (hasMerged && !wroteErrors && mergedEl.TryGetProperty("errorCount", out var extraErrs))
                {
                    writer.WritePropertyName("errorCount");
                    extraErrs.WriteTo(writer);
                }

                if (hasMerged && !wroteWarnings && mergedEl.TryGetProperty("warningCount", out var extraWarns))
                {
                    writer.WritePropertyName("warningCount");
                    extraWarns.WriteTo(writer);
                }

                if (hasMerged && !wroteInfos && mergedEl.TryGetProperty("infoCount", out var extraInfos))
                {
                    writer.WritePropertyName("infoCount");
                    extraInfos.WriteTo(writer);
                }

                writer.WriteEndObject();
            }

            return System.Text.Encoding.UTF8.GetString(buffer.WrittenSpan);
        }

        catch
        {
            return null;
        }
    }

    private string HandlePowerQueryAnalyzePool(Dictionary<string, string> args, string body) =>
        HandlePowerQueryEngineAnalyzePool(args, body, "analyze");

    private string HandlePowerQueryOutlinePool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();

        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "outline", projectArg, trimmedName, null, 0, null, parseError, null);
        }

        var resolvedName = payload.Name?.Trim();
        var formula = payload.Formula;

        if (formula is null)
        {
            var fetched = FetchLightweightFormulasOnPool(projectArg, resolvedName);
            var wb = fetched.Value;
            var found = wb?.Queries.FirstOrDefault(
                q => !string.IsNullOrWhiteSpace(resolvedName)
                    && string.Equals(q.Name, resolvedName, StringComparison.OrdinalIgnoreCase)
            );

            if (found is null)
            {
                return SerializeMutation(
                    false,
                    "outline",
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    fetched.Refusal ?? wb?.Refusal
                        ?? (string.IsNullOrWhiteSpace(trimmedName)
                            ? "Pass name=<query> or POST an M formula body to outline."
                            : $"Query '{trimmedName}' was not found."),
                    null
                );
            }

            formula = found.Formula;
        }

        var script =
            $"window.xlidePowerQuery ? window.xlidePowerQuery.outline({JsonString(formula)}) : {{ ok: false, refusal: \"Power Query parser is not loaded on the editor page.\" }}";
        return RunPqPageJson("outline", script);
    }

    private string HandlePowerQueryLineagePool(Dictionary<string, string> args)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();

        var fetched = FetchLightweightFormulasOnPool(projectArg, trimmedName);
        var wb = fetched.Value;

        if (!fetched.Ok || wb is null || wb.Refusal is not null)
        {
            return SerializeMutation(
                false,
                "lineage",
                projectArg,
                trimmedName,
                null,
                0,
                null,
                fetched.Refusal ?? wb?.Refusal ?? "Workbook project was not found.",
                null
            );
        }

        var inputsJson = JsonSerializer.Serialize(
            wb.Queries,
            PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
        );
        var focusExpr = string.IsNullOrWhiteSpace(trimmedName) ? "null" : JsonString(trimmedName);
        var script =
            $"window.xlidePowerQuery ? Object.assign({{ project: {JsonString(wb.Display)} }}, window.xlidePowerQuery.lineage({inputsJson}, {focusExpr})) : {{ ok: false, refusal: \"Power Query lineage engine is not loaded on the editor page.\" }}";
        return RunPqPageJson("lineage", script);
    }

    private string HandlePowerQueryReferencesPool(Dictionary<string, string> args)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();

        if (string.IsNullOrWhiteSpace(trimmedName))
        {
            return SerializeMutation(
                false,
                "references",
                projectArg,
                null,
                null,
                0,
                null,
                "Query name is required (pass name=<query>).",
                null
            );
        }

        var fetched = FetchLightweightFormulasOnPool(projectArg, trimmedName);
        var wb = fetched.Value;

        if (!fetched.Ok || wb is null || wb.Refusal is not null)
        {
            return SerializeMutation(
                false,
                "references",
                projectArg,
                trimmedName,
                null,
                0,
                null,
                fetched.Refusal ?? wb?.Refusal ?? "Workbook project was not found.",
                null
            );
        }

        var inputsJson = JsonSerializer.Serialize(
            wb.Queries,
            PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
        );
        var script =
            $"window.xlidePowerQuery ? Object.assign({{ project: {JsonString(wb.Display)} }}, window.xlidePowerQuery.references({inputsJson}, {JsonString(trimmedName)})) : {{ ok: false, refusal: \"Power Query reference engine is not loaded on the editor page.\" }}";
        return RunPqPageJson("references", script);
    }

    private string HandlePowerQueryFormatPool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();
        var apply = ParseOptionalBool(args, "apply") == true;

        var resolvedProject = projectArg?.Trim();
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "format", projectArg, trimmedName, null, 0, null, parseError, null);
        }

        var resolvedName = payload.Name?.Trim();
        var formula = payload.Formula;

        if (formula is null)
        {
            var fetched = FetchLightweightFormulasOnPool(projectArg, resolvedName);
            var wb = fetched.Value;
            var found = wb?.Queries.FirstOrDefault(
                q => !string.IsNullOrWhiteSpace(resolvedName)
                    && string.Equals(q.Name, resolvedName, StringComparison.OrdinalIgnoreCase)
            );

            if (wb is null || wb.Refusal is not null || found is null)
            {
                return SerializeMutation(
                    false,
                    "format",
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    fetched.Refusal ?? wb?.Refusal
                        ?? (string.IsNullOrWhiteSpace(trimmedName)
                            ? "Pass name=<query> or POST an M formula body to format."
                            : $"Query '{trimmedName}' was not found."),
                    null
                );
            }

            formula = found.Formula;
            resolvedProject = wb.ProjectId;
            resolvedName = found.Name;
        }

        var script =
            $"window.xlidePowerQuery ? window.xlidePowerQuery.format({JsonString(formula)}) : {{ ok: false, refusal: \"Power Query formatter is not loaded on the editor page.\" }}";
        var formatJson = RunPqPageJson("format", script);

        if (!apply)
        {
            return formatJson;
        }

        if (string.IsNullOrWhiteSpace(resolvedName))
        {
            return SerializeMutation(
                false,
                "format",
                resolvedProject,
                null,
                null,
                0,
                null,
                "apply=1 requires name=<query>.",
                null
            );
        }

        string? formatted = null;
        var changed = true;

        try
        {
            using var doc = JsonDocument.Parse(formatJson);

            if (doc.RootElement.TryGetProperty("formatted", out var f))
            {
                formatted = f.GetString();
            }

            if (
                doc.RootElement.TryGetProperty("changed", out var c)
                && c.ValueKind is JsonValueKind.True or JsonValueKind.False
            )
            {
                changed = c.GetBoolean();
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

        if (!changed)
        {
            return SerializeMutation(
                true,
                "format",
                DisplayFromProjectId(resolvedProject) ?? resolvedProject,
                resolvedName,
                null,
                0,
                $"'{resolvedName}' is already formatted (no workbook change).",
                null,
                null
            );
        }

        var updateArgs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["action"] = "update",
            ["name"] = resolvedName
        };

        if (!string.IsNullOrWhiteSpace(resolvedProject))
        {
            updateArgs["project"] = resolvedProject;
        }

        var writeBody = JsonSerializer.Serialize(
            new PowerQueryWriteBody(resolvedName, null, formatted, null, null, null, null),
            PowerQueryJsonContext.Default.PowerQueryWriteBody
        );
        return CrossToHostJson(
            "powerquery",
            ResolveBudget(args, 5),
            () => HandlePowerQueryOnHost(updateArgs, writeBody)
        );
    }

    private string HandlePowerQueryUpdatePool(Dictionary<string, string> args, string body, bool onHostThread)
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            args.TryGetValue("project", out var projectArg);
            args.TryGetValue("name", out var nameArg);
            return SerializeMutation(false, "update", projectArg, nameArg, null, 0, null, parseError, null);
        }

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
                var fetched = FetchLightweightFormulasOnPool(projectArg, queryName);
                var wb = fetched.Value;

                if (!fetched.Ok || wb is null || wb.Refusal is not null)
                {
                    return SerializeMutation(
                        false,
                        "update",
                        projectArg,
                        queryName,
                        newName,
                        0,
                        null,
                        fetched.Refusal ?? wb?.Refusal ?? "Workbook project was not found.",
                        null
                    );
                }

                var queriesForRewrite = payload.Formula is not null
                    ?
                    [
                        .. wb.Queries.Select(
                            q => string.Equals(q.Name, queryName, StringComparison.OrdinalIgnoreCase)
                                ? q with { Formula = payload.Formula }
                                : q
                        )
                    ]
                    : wb.Queries;
                var inputsJson = JsonSerializer.Serialize(
                    queriesForRewrite,
                    PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
                );
                var script =
                    $"window.xlidePowerQuery ? window.xlidePowerQuery.rewriteReferences({inputsJson}, {JsonString(queryName)}, {JsonString(newName)}) : null";
                var (answered, _, rewriteJson, err) = RunPageScript(script, null, 8000);

                if (!answered || err is not null || string.IsNullOrWhiteSpace(rewriteJson) || rewriteJson == "null")
                {
                    // Never silently rename without rewriting references when rewriteReferences=1 was requested.
                    return SerializeMutation(
                        false,
                        "update",
                        wb.Display,
                        queryName,
                        newName,
                        0,
                        null,
                        err
                            ?? "Could not compute dependent reference rewrites on the editor page; rename cancelled to keep references intact.",
                        null
                    );
                }

                PowerQueryRelatedUpdate[]? computed;

                try
                {
                    using var doc = JsonDocument.Parse(rewriteJson);
                    computed = doc.RootElement.TryGetProperty("relatedUpdates", out var relEl)
                        ? JsonSerializer.Deserialize(
                            relEl.GetRawText(),
                            PowerQueryJsonContext.Default.PowerQueryRelatedUpdateArray
                        )
                        : [];
                }

                catch (Exception ex)
                {
                    return SerializeMutation(
                        false,
                        "update",
                        wb.Display,
                        queryName,
                        newName,
                        0,
                        null,
                        $"Could not parse dependent reference rewrites: {ex.Message}",
                        null
                    );
                }

                // Pin the exact resolved workbook so host write cannot target a different workbook.
                var pinnedArgs = new Dictionary<string, string>(args, StringComparer.OrdinalIgnoreCase)
                {
                    ["project"] = wb.ProjectId
                };
                var enriched = payload with { RelatedUpdates = computed ?? [] };
                var enrichedJson = JsonSerializer.Serialize(
                    enriched,
                    PowerQueryJsonContext.Default.PowerQueryWriteBody
                );
                return CrossToHostJson(
                    "powerquery",
                    ResolveBudget(args, 5),
                    () => HandlePowerQueryOnHost(pinnedArgs, enrichedJson)
                );
            }
        }

        return CrossToHostJson("powerquery", ResolveBudget(args, 5), () => HandlePowerQueryOnHost(args, body));
    }

    private string CrossToHostJson(string routeName, TimeSpan budget, Func<string> work)
    {
        var result = CrossToHostWithBudget(routeName, budget, work);

        if (result.Ok && result.Value is not null)
        {
            return result.Value;
        }

        return SerializeMutation(
            false,
            routeName,
            null,
            null,
            null,
            0,
            null,
            result.Refusal ?? $"Power Query '{routeName}' failed.",
            null
        );
    }

    private HostCrossingResult<T> CrossToHostWithBudget<T>(string routeName, TimeSpan budget, Func<T> work)
    {
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            try
            {
                return new HostCrossingResult<T>(true, work(), null);
            }

            catch (Exception ex)
            {
                return new HostCrossingResult<T>(false, default, ex.Message);
            }
        }

        var surface = _editorSurface;

        if (surface is null)
        {
            return new HostCrossingResult<T>(false, default, "Editor surface is not running.");
        }

        var began = Environment.TickCount64;
        var timedOut = 0;
        var done = new TaskCompletionSource<HostCrossingResult<T>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var queued = surface.RunOnHostThread(() =>
        {
            if (Volatile.Read(ref timedOut) != 0)
            {
                return;
            }

            _laneHolder = routeName;
            Interlocked.Exchange(ref _laneHeldSince, Environment.TickCount64);

            try
            {
                PerfCounters.Marshal(Environment.TickCount64 - began);
                done.TrySetResult(new HostCrossingResult<T>(true, work(), null));
            }

            catch (Exception ex)
            {
                done.TrySetResult(new HostCrossingResult<T>(false, default, ex.Message));
            }

            finally
            {
                _laneHolder = null;
            }
        });

        if (!queued)
        {
            return new HostCrossingResult<T>(false, default, "Editor host thread is no longer accepting work.");
        }

        if (!done.Task.Wait(budget))
        {
            Interlocked.Exchange(ref timedOut, 1);
            return new HostCrossingResult<T>(
                false,
                default,
                $"Power Query '{routeName}' did not finish within {(int)budget.TotalSeconds}s (Excel may be waiting on a dialog or slow data source)."
            );
        }

        return done.Task.Result;
    }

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
