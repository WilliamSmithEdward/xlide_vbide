using System.Runtime.InteropServices;
using System.Text.Json;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    private ApiServer.ApiReply? TryAnswerEngineRoute(ApiServer.ApiRequest request)
    {
        switch (request.Route)
        {
            case "userform":
                {
                    // No host thread, twice over: enumeration is pure Win32, and the one moment
                    // this route matters - watching or closing a modally RUNNING form - is
                    // exactly when the host thread is parked inside the Run command until that
                    // form goes away. A host-bound route here would deadlock against its caller.
                    request.Query.TryGetValue("action", out var formAction);
                    request.Query.TryGetValue("caption", out var formCaption);

                    if (string.Equals(formAction, "close", StringComparison.OrdinalIgnoreCase))
                    {
                        var closed = DialogWatch.CloseRunningForm(formCaption);
                        return ApiServer.ApiReply.Json(
                            System.Text.Json.JsonSerializer.Serialize(
                                new DebugCommandReply(closed, 0, closed ? "closed" : "no running form matched"),
                                DebugJsonContext.Default.DebugCommandReply
                            )
                        );
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugUserFormsReply(DialogWatch.RunningForms()),
                            DebugJsonContext.Default.DebugUserFormsReply
                        )
                    );
                }

            case "engine" when request.Query.TryGetValue("module", out var engineModule) && engineModule.Length > 0:
                {
                    // Pool-side so engine IPC waits never block the Office STA host thread.
                    var wantEngineText = Flag(request, "text");
                    string? surface = null;

                    if (_editorSurface is { } engineHost)
                    {
                        if (
                            CrossPoolRouteToHost(
                                engineHost,
                                request,
                                () =>
                                {
                                    surface = _editorSurface?.TextOf(engineModule, DisplayFromProjectId(_shownProject));
                                },
                                trackDialogs: false
                            ) is { } engineHostError
                        )
                        {
                            return engineHostError;
                        }
                    }

                    try
                    {
                        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(5));
                        var held = _analysis
                            ?.LiveSourceAsync(engineModule, wantEngineText, deadline.Token)
                            .GetAwaiter()
                            .GetResult();

                        var engineHeld = held?.TryGetProperty("held", out var heldValue) == true
                            && heldValue.GetBoolean();
                        var engineLines = held?.TryGetProperty("lines", out var linesValue) == true
                            ? linesValue.GetInt32()
                            : 0;
                        var engineSource = held?.TryGetProperty("source", out var sourceValue) == true
                            && sourceValue.ValueKind == System.Text.Json.JsonValueKind.String
                            ? sourceValue.GetString()
                            : null;

                        var quick = _analysis
                            ?.QuickLaneLiveSourceAsync(engineModule, deadline.Token)
                            .GetAwaiter()
                            .GetResult();
                        var quickHeld = quick?.TryGetProperty("held", out var quickHeldValue) == true
                            && quickHeldValue.GetBoolean();
                        var quickSource = quick?.TryGetProperty("source", out var quickSourceValue) == true
                            && quickSourceValue.ValueKind == System.Text.Json.JsonValueKind.String
                            ? quickSourceValue.GetString()
                            : null;

                        return ApiServer.ApiReply.Json(
                            System.Text.Json.JsonSerializer.Serialize(
                                new DebugEngineSourceReply(
                                    engineModule,
                                    engineHeld,
                                    engineLines,
                                    surface?.Split('\n').Length ?? 0,
                                    ContentKey(engineSource),
                                    ContentKey(surface),
                                    wantEngineText ? engineSource : null,
                                    wantEngineText ? surface : null,
                                    _analysis?.QuickLaneIsUp == true,
                                    quickHeld,
                                    ContentKey(quickSource)
                                ),
                                DebugJsonContext.Default.DebugEngineSourceReply
                            )
                        );
                    }

                    catch (Exception ex)
                    {
                        return ApiError($"the engine's copy could not be read ({ex.GetType().Name})");
                    }
                }

            case "analysis":
                {
                    request.Query.TryGetValue("rule", out var analysisRule);
                    request.Query.TryGetValue("severity", out var analysisSeverity);
                    request.Query.TryGetValue("project", out var suppressProject);

                    var hasSuppress = request.Query.TryGetValue("module", out var suppressModule)
                        && suppressModule.Length > 0;
                    var suppressLine = 0;
                    string? suppressCode = null;

                    if (hasSuppress)
                    {
                        if (
                            !request.Query.TryGetValue("line", out var suppressLineText)
                            || !int.TryParse(suppressLineText, out suppressLine)
                            || suppressLine < 1
                            || !request.Query.TryGetValue("code", out suppressCode)
                            || suppressCode.Length == 0
                        )
                        {
                            return ApiError("suppressing inline takes module=, line= (1-based) and code=");
                        }
                    }

                    if (analysisRule is { Length: > 0 } || analysisSeverity is { Length: > 0 })
                    {
                        if (analysisRule is not { Length: > 0 } || analysisSeverity is not { Length: > 0 })
                        {
                            return ApiError(
                                "changing a rule takes both rule= and severity=; a bare GET lists the catalog"
                            );
                        }
                    }

                    // Fetch the catalog on the pool thread so engine IPC never stalls the STA host thread.
                    var analysisCatalog = AnalysisRuleCatalogAsync()
                        .GetAwaiter()
                        .GetResult();

                    if (analysisCatalog is null)
                    {
                        return ApiError("the analysis engine is not up, so the rule catalog cannot be read");
                    }

                    if (_editorSurface is not { } analysisHost)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    string? analysisJson = null;
                    var analysisMutates = hasSuppress
                        || (analysisRule is { Length: > 0 } && analysisSeverity is { Length: > 0 });

                    if (
                        CrossPoolRouteToHost(
                            analysisHost,
                            request,
                            () =>
                            {
                                string? analysisDetail = null;

                                if (hasSuppress)
                                {
                                    analysisDetail = SuppressFinding(
                                        suppressModule!,
                                        suppressProject,
                                        suppressLine,
                                        suppressCode!,
                                        analysisCatalog
                                    )
                                        ?? $"suppressed {suppressCode} at {suppressModule}({suppressLine}) with an inline directive";
                                }

                                if (analysisRule is { Length: > 0 } && analysisSeverity is { Length: > 0 })
                                {
                                    analysisDetail = ApplyRuleSeverity(analysisCatalog, analysisRule, analysisSeverity);
                                }

                                var standing = _settings.AnalysisRuleSeverityOverrides;
                                var analysisRows = analysisCatalog.Rules
                                    .Select(
                                        rule => new DebugAnalysisRuleRow(
                                            rule.Code,
                                            rule.Title,
                                            rule.Category,
                                            rule.DefaultSeverity,
                                            rule.Allowed,
                                            rule.SuppressionScopes,
                                            standing is not null && standing.TryGetValue(rule.Code, out var held)
                                                ? held
                                                : null
                                        )
                                    )
                                    .ToArray();

                                analysisJson = System.Text.Json.JsonSerializer.Serialize(
                                    new DebugAnalysisReply(analysisDetail, SettingsPath, analysisRows),
                                    DebugJsonContext.Default.DebugAnalysisReply
                                );
                            },
                            trackDialogs: analysisMutates
                        ) is { } analysisHostError
                    )
                    {
                        return analysisHostError;
                    }

                    return analysisJson is not null
                        ? ApiServer.ApiReply.Json(analysisJson)
                        : ApiError("the host thread did not answer in time");
                }

            case "reference" when request.Query.TryGetValue("action", out var referenceAction)
                && string.Equals(referenceAction, "add", StringComparison.OrdinalIgnoreCase):
                {
                    if (!request.Query.TryGetValue("module", out var referenceModule) || referenceModule.Length == 0)
                    {
                        return ApiError(
                            "reference?action=add needs module=<name> and line=<n>: "
                                + "it applies the fix the finding on that line offers"
                        );
                    }

                    request.Query.TryGetValue("project", out var referenceProject);

                    if (
                        !(request.Query.TryGetValue("line", out var referenceLineText)
                            && int.TryParse(referenceLineText, out var referenceLine)
                            && referenceLine >= 1)
                    )
                    {
                        return ApiError(
                            "reference?action=add needs line=<n>, one-based, naming the line the finding is on"
                        );
                    }

                    var hasColumn = request.Query.TryGetValue("column", out var referenceColumnText);
                    var referenceColumn = hasColumn && int.TryParse(referenceColumnText, out var parsedColumn)
                        ? parsedColumn
                        : 1;

                    if (_analysis is not { } referenceAnalysis)
                    {
                        return ApiError("the engine is not up, so no fix can be asked for");
                    }

                    if (_editorSurface is not { } referenceHost)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    string? referenceError = null;
                    string? referenceSource = null;
                    string? referenceOwner = null;

                    if (
                        CrossPoolRouteToHost(
                            referenceHost,
                            request,
                            () =>
                            {
                                if (
                                    ResolveNamedProject(referenceProject, out var referenceUnknown) is null
                                        && referenceUnknown is not null
                                )
                                {
                                    referenceError = referenceUnknown;
                                    return;
                                }

                                referenceOwner = ProjectIdFromDisplay(referenceProject) ?? _shownProject;
                                referenceSource = _editorSurface?.TextOf(referenceModule, referenceProject);

                                if (referenceSource is null)
                                {
                                    using var component = FindComponent(referenceModule, referenceOwner, out _);
                                    referenceSource = component is null ? null : ProjectReader.ReadSource(component);
                                }
                            },
                            trackDialogs: false
                        ) is { } readHostError
                    )
                    {
                        return readHostError;
                    }

                    if (referenceError is not null)
                    {
                        return ApiError(referenceError);
                    }

                    if (referenceSource is null)
                    {
                        return ApiError(
                            $"there is no module named {referenceModule}"
                                + (referenceProject is null ? "" : $" in {referenceProject}")
                        );
                    }

                    var referenceStarts = Xlide.Vbe.Core.Engine.TextPositions.LineStarts(referenceSource);
                    var referenceStart = Xlide.Vbe.Core.Engine.TextPositions.ToOffset(
                        referenceStarts,
                        referenceLine,
                        referenceColumn
                    );
                    var referenceEnd = hasColumn
                        ? referenceStart
                        : Xlide.Vbe.Core.Engine.TextPositions.ToOffset(referenceStarts, referenceLine + 1, 1) - 1;

                    Xlide.Vbe.Core.Engine.EngineCodeAction[] offered;

                    try
                    {
                        using var codeActionDeadline = new CancellationTokenSource(TimeSpan.FromSeconds(10));
                        offered = referenceAnalysis
                            .CodeActionsAsync(
                                referenceModule,
                                referenceStart,
                                Math.Max(referenceStart, referenceEnd),
                                codeActionDeadline.Token,
                                projectId: referenceOwner,
                                declareVariablePosition: _settings.DeclareVariablePosition
                            )
                            .GetAwaiter()
                            .GetResult();
                    }

                    catch (Exception ex)
                    {
                        return ApiError($"could not inspect reference fixes on {referenceModule}: {ex.Message}");
                    }

                    var fix = offered.FirstOrDefault(
                        one => string.Equals(one.Command, "addLibraryReference", StringComparison.Ordinal)
                    );

                    if (fix?.Arguments is not { Length: >= 3 } fixArguments)
                    {
                        return ApiError(
                            $"no reference fix is offered on {referenceModule} line {referenceLine}. "
                                + $"Offered there: {(offered.Length == 0 ? "nothing" : string.Join("; ", offered.Select(one => one.Title)))}"
                        );
                    }

                    string? addResultJson = null;

                    if (
                        CrossPoolRouteToHost(
                            referenceHost,
                            request,
                            () =>
                            {
                                var referenceRefused = AddLibraryReference(
                                    fixArguments[0],
                                    fixArguments[1],
                                    fixArguments[2],
                                    referenceProject,
                                    out var referenceAdded
                                );
                                addResultJson = referenceRefused is not null
                                    ? HostError(referenceRefused)
                                    : System.Text.Json.JsonSerializer.Serialize(
                                        new DebugReferenceAddedReply(
                                            true,
                                            fixArguments[1],
                                            fixArguments[2],
                                            referenceAdded
                                        ),
                                        DebugJsonContext.Default.DebugReferenceAddedReply
                                    );
                            },
                            trackDialogs: true
                        ) is { } addHostError
                    )
                    {
                        return addHostError;
                    }

                    return addResultJson is not null
                        ? ApiServer.ApiReply.Json(addResultJson)
                        : ApiError("the host thread did not answer in time");
                }

            case "outline" when request.Query.TryGetValue("module", out var outlineModule) && outlineModule.Length > 0:
                {
                    if (_analysis is not { } outlineAnalysis)
                    {
                        return ApiError("the analysis engine is not up");
                    }

                    if (_editorSurface is not { } outlineHost)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    request.Query.TryGetValue("project", out var outlineProject);
                    string? outlineOwner = null;
                    string? outlineUnknown = null;

                    if (
                        CrossPoolRouteToHost(
                            outlineHost,
                            request,
                            () =>
                            {
                                outlineOwner = ResolveNamedProject(outlineProject, out outlineUnknown);
                            },
                            trackDialogs: false
                        ) is { } outlineHostError
                    )
                    {
                        return outlineHostError;
                    }

                    if (outlineUnknown is not null)
                    {
                        return ApiError(outlineUnknown);
                    }

                    try
                    {
                        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                        var answered = outlineAnalysis
                            .OutlineAsync(outlineModule, outlineOwner, source: null, deadline.Token)
                            .GetAwaiter()
                            .GetResult();

                        if (answered is null)
                        {
                            return ApiError($"'{outlineModule}' could not be outlined");
                        }

                        return ApiServer.ApiReply.Json(
                            System.Text.Json.JsonSerializer.Serialize(
                                new DebugOutlineReply(
                                    outlineModule,
                                    [.. answered.Select(p => new DebugProcedureRow(p.Name, p.Kind, p.Line))]
                                ),
                                DebugJsonContext.Default.DebugOutlineReply
                            )
                        );
                    }

                    catch (Exception ex)
                    {
                        return ApiError($"outline failed: {ex.Message.Trim()}");
                    }
                }

            case "sync" when !(request.Query.TryGetValue("action", out var syncRouteAction)
                && syncRouteAction == "settings"):
                {
                    // Keep every sync query argument read in the route case for the argument audit.
                    request.Query.TryGetValue("direction", out _);
                    request.Query.TryGetValue("project", out _);
                    request.Query.TryGetValue("folder", out _);
                    request.Query.TryGetValue("mode", out _);
                    request.Query.TryGetValue("select", out _);

                    if (_editorSurface is not { } syncHost)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    var isSyncApply = syncRouteAction == "apply";

                    if (isSyncApply && Interlocked.CompareExchange(ref _syncApplyInFlight, 1, 0) != 0)
                    {
                        return ApiServer.ApiReply.Json(Refuse("An import/export apply is already in progress."));
                    }

                    try
                    {
                        SyncInputs? syncInputs = null;
                        string? syncRefusal = null;
                        HashSet<string>? unwrittenBefore = null;

                        if (
                            CrossPoolRouteToHost(
                                syncHost,
                                request,
                                () =>
                                {
                                    unwrittenBefore = CaptureUnwrittenAndFlushForSync();
                                    TryGatherSyncInputs(request.Query, out syncInputs, out syncRefusal);
                                },
                                trackDialogs: false
                            ) is { } gatherHostError
                        )
                        {
                            return gatherHostError;
                        }

                        if (syncRefusal is not null || syncInputs is null)
                        {
                            return ApiServer.ApiReply.Json(syncRefusal ?? Refuse("No project is open."));
                        }

                        var (plan, planner) = BuildPlan(syncInputs);

                        if (!isSyncApply)
                        {
                            return ApiServer.ApiReply.Json(
                                System.Text.Json.JsonSerializer.Serialize(
                                    SyncPlanReplyFor(plan, planner),
                                    SyncJsonContext.Default.SyncPlanReply
                                )
                            );
                        }

                        string? appliedJson = null;

                        if (
                            CrossPoolRouteToHost(
                                syncHost,
                                request,
                                () =>
                                {
                                    appliedJson = ApplySyncWithPlan(
                                        request.Query,
                                        request.Body,
                                        syncInputs,
                                        plan,
                                        unwrittenBefore!
                                    );
                                },
                                trackDialogs: true
                            ) is { } applyHostError
                        )
                        {
                            return applyHostError;
                        }

                        return appliedJson is not null
                            ? ApiServer.ApiReply.Json(appliedJson)
                            : ApiError("the host thread did not answer in time");
                    }

                    catch (Exception ex)
                    {
                        Log.Error("sync: the request failed", ex);
                        return ApiServer.ApiReply.Json(
                            System.Text.Json.JsonSerializer.Serialize(
                                new SyncErrorReply($"sync failed: {ex.Message.Trim()}"),
                                SyncJsonContext.Default.SyncErrorReply
                            )
                        );
                    }

                    finally
                    {
                        if (isSyncApply)
                        {
                            Volatile.Write(ref _syncApplyInFlight, 0);
                        }
                    }
                }

            case "stats":
                {
                    var placement = PerfCounters.PlacementSnapshot();
                    var marshal = PerfCounters.MarshalSnapshot();
                    var refresh = PerfCounters.RefreshSnapshot();
                    var follow = PerfCounters.FollowSnapshot();
                    // Read from THIS pool thread, never crossed to the host: the whole value of
                    // these is that they answer while the host thread is the thing that is stuck.
                    var queue = _editorSurface?.MarshalQueueState()
                        ?? (Depth: 0, LastDrainAgeMs: -1L, LastEnqueueAgeMs: -1L);
                    System.Threading.ThreadPool.GetMaxThreads(out var poolMaxWorkers, out _);
                    System.Threading.ThreadPool.GetAvailableThreads(out var poolFreeWorkers, out _);
                    var messages = WebView.WebView2Surface.MessageTap.Totals;
                    using var self = System.Diagnostics.Process.GetCurrentProcess();
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugStatsReply(
                                UptimeSeconds: (Environment.TickCount64 - PerfCounters.StartedAt) / 1000,
                                ManagedMemoryBytes: GC.GetTotalMemory(forceFullCollection: false),
                                WorkingSetBytes: Environment.WorkingSet,
                                HandleCount: self.HandleCount,
                                GcCounts:
                                [
                                    GC.CollectionCount(0),
                                    GC.CollectionCount(1),
                                    GC.CollectionCount(2)
                                ],
                                PlacementFullPasses: placement.FullPasses,
                                PlacementFastPasses: placement.FastPasses,
                                PlacementFastTotalMs: placement.FastTotalMs,
                                PlacementFastMaxMs: placement.FastMaxMs,
                                WindowEvents: refresh.Events,
                                RefreshPasses: refresh.Passes,
                                RefreshTotalMs: refresh.TotalMs,
                                RefreshMaxMs: refresh.MaxMs,
                                OverlayMs: follow.OverlayMs,
                                BrowserMs: follow.BrowserMs,
                                BrowserCalls: follow.BrowserCalls,
                                PlacementLastMs: placement.LastMs,
                                PlacementMaxMs: placement.MaxMs,
                                MarshalCount: marshal.Count,
                                MarshalLastMs: marshal.LastMs,
                                MarshalMaxMs: marshal.MaxMs,
                                LogLines: PerfCounters.LogLineCount,
                                PollIntervalMs: PerfCounters.PollIntervalMs,
                                MessagesToPage: messages.ToPage,
                                MessagesToHost: messages.ToHost,
                                HeartbeatAgeMs: PerfCounters.HeartbeatAgeMs,
                                DialogsStanding: DialogWatch.Dialogs().Length,
                                ComWrappersTaken: Com.ComRuntime.WrappersTaken,
                                ComWrappersGivenBack: Com.ComRuntime.WrappersGivenBack,
                                ComWrappersDisposed: Com.ComRuntime.WrappersDisposed,
                                ComWrappersLive: Com.ComRuntime.WrappersLive,
                                LaneHolder: _laneHolder,
                                LaneHeldMs: _laneHolder is null
                                    ? 0
                                    : Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince),
                                MarshalQueueDepth: queue.Depth,
                                MarshalLastDrainMs: queue.LastDrainAgeMs,
                                MarshalLastEnqueueMs: queue.LastEnqueueAgeMs,
                                PoolBusyWorkers: poolMaxWorkers - poolFreeWorkers,
                                PoolPending: System.Threading.ThreadPool.PendingWorkItemCount,
                                PoolThreads: System.Threading.ThreadPool.ThreadCount
                            ),
                            DebugJsonContext.Default.DebugStatsReply
                        )
                    );
                }
        }

        return null;
    }
}
