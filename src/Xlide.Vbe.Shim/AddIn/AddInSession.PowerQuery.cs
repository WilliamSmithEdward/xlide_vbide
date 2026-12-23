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
}
