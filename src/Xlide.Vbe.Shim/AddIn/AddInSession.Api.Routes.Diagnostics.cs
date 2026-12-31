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
    private ApiServer.ApiReply? TryAnswerDiagnosticsRoute(ApiServer.ApiRequest request)
    {
        switch (request.Route)
        {
            // SOURCE CONTROL, POOL-SIDE: git takes seconds and the host lane's budget is three,
            // so the route crosses to the host thread only to read the project and to write it,
            // and runs git between the crossings on this thread. Every argument is read HERE,
            // discarded, because the argument audit attributes reads to the nearest route case
            // and the real reads sit in the gather, which runs on the host.
            case "scm":
                {
                    request.Query.TryGetValue("action", out _);
                    request.Query.TryGetValue("project", out _);
                    request.Query.TryGetValue("module", out _);
                    request.Query.TryGetValue("ref", out _);
                    request.Query.TryGetValue("message", out _);
                    request.Query.TryGetValue("folder", out _);
                    request.Query.TryGetValue("name", out _);
                    request.Query.TryGetValue("email", out _);
                    request.Query.TryGetValue("url", out _);
                    request.Query.TryGetValue("remote", out _);
                    request.Query.TryGetValue("limit", out _);
                    request.Query.TryGetValue("by", out _);
                    return ApiServer.ApiReply.Json(AnswerScmFromPool(request.Query, request.Body));
                }

            case "powerquery":
                {
                    request.Query.TryGetValue("action", out _);
                    request.Query.TryGetValue("project", out _);
                    request.Query.TryGetValue("name", out _);
                    request.Query.TryGetValue("newName", out _);
                    request.Query.TryGetValue("description", out _);
                    request.Query.TryGetValue("deleteConnection", out _);
                    request.Query.TryGetValue("rewriteReferences", out _);
                    request.Query.TryGetValue("includeAnalysis", out _);
                    request.Query.TryGetValue("open", out _);
                    request.Query.TryGetValue("modal", out _);
                    request.Query.TryGetValue("apply", out _);
                    request.Query.TryGetValue("target", out _);
                    request.Query.TryGetValue("sheet", out _);
                    request.Query.TryGetValue("cell", out _);
                    request.Query.TryGetValue("tableName", out _);
                    request.Query.TryGetValue("mode", out _);
                    request.Query.TryGetValue("step", out _);
                    request.Query.TryGetValue("maxRows", out _);
                    request.Query.TryGetValue("maxColumns", out _);
                    request.Query.TryGetValue("drillPath", out _);
                    request.Query.TryGetValue("waitMs", out _);
                    request.Query.TryGetValue("enabled", out _);
                    request.Query.TryGetValue("fastCombine", out _);
                    request.Query.TryGetValue("prefix", out _);
                    request.Query.TryGetValue("search", out _);
                    request.Query.TryGetValue("namespace", out _);
                    request.Query.TryGetValue("kind", out _);
                    request.Query.TryGetValue("limit", out _);
                    return ApiServer.ApiReply.Json(HandlePowerQueryApiPool(request));
                }

            // The agent front door. Pool-side and host-free on purpose: orientation must answer
            // even while the host thread is busy or wedged, which is exactly when a caller that
            // has never seen this api is most likely to be asking what it is looking at.
            case "agent":
                {
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            AgentGuide.FrontDoor(
                                AgentBaseUrl(),
                                Engine.HostApp.Name,
                                Environment.ProcessId,
                                _analysis?.IsReady == true,
                                ShimBuiltUtc()
                            ),
                            DebugJsonContext.Default.DebugAgentReply
                        )
                    );
                }

            // The fleet, host-free like the front door: the discovery files name every live
            // session, and this is the list the inside door's `@` prefix addresses. Ports,
            // tokens and agent urls are deliberately absent from the reply - one door's caller
            // is not handed the keys to every other door; the `@` proxy uses them unseen.
            case "sessions":
                {
                    var fleet = LiveSessions();
                    var rows = new DebugSessionRow[fleet.Count];

                    for (var at = 0; at < fleet.Count; at++)
                    {
                        rows[at] = new DebugSessionRow(
                            fleet[at].Pid,
                            fleet[at].Host,
                            fleet[at].StartedAt,
                            fleet[at].Pid == Environment.ProcessId
                        );
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugSessionsReply(rows),
                            DebugJsonContext.Default.DebugSessionsReply
                        )
                    );
                }

            case "agent/routes":
                {
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            AgentGuide.RouteTable(AgentBaseUrl()),
                            DebugJsonContext.Default.DebugAgentRoutesReply
                        )
                    );
                }

            case "agent/route" when request.Query.TryGetValue("name", out var helpName) && helpName.Length > 0:
                {
                    if (AgentGuide.OneRoute(helpName) is not { } row)
                    {
                        return ApiError(
                            $"no route named '{helpName}'; the names are "
                                + string.Join(", ", AgentGuide.Routes.Select(one => one.Name))
                        );
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(row, DebugJsonContext.Default.DebugAgentRouteRow)
                    );
                }

            case "agent/route":
                return ApiError("agent/route needs name=<route>; agent/routes lists them all");

            case "agent/examples":
                {
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            AgentGuide.Examples(AgentBaseUrl()),
                            DebugJsonContext.Default.DebugAgentExamplesReply
                        )
                    );
                }

            // What the language service KNOWS, passed through from the engine verbatim: the
            // engine's reply is the contract, and reshaping it here would be a second copy that
            // drifts. Pool-side because the pipe answers on its own thread - no host needed.
            case "model":
                {
                    if (_analysis?.Engine is not { } modelEngine)
                    {
                        return ApiError("the analysis engine is not up");
                    }

                    request.Query.TryGetValue("type", out var modelType);

                    try
                    {
                        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                        var known = modelEngine
                            .KnowledgeModelAsync(modelType, deadline.Token)
                            .GetAwaiter()
                            .GetResult();

                        return known is { } model
                            ? ApiServer.ApiReply.Json(model.GetRawText())
                            : ApiError("the engine did not answer the model request");
                    }

                    catch (Exception ex)
                    {
                        return ApiError($"model failed: {ex.Message.Trim()}");
                    }
                }

            case "analyzer":
                {
                    if (_analysis?.Engine is not { } rulesEngine)
                    {
                        return ApiError("the analysis engine is not up");
                    }

                    try
                    {
                        using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                        var known = rulesEngine
                            .KnowledgeAnalyzerAsync(deadline.Token)
                            .GetAwaiter()
                            .GetResult();

                        return known is { } rules
                            ? ApiServer.ApiReply.Json(rules.GetRawText())
                            : ApiError("the engine did not answer the rules request");
                    }

                    catch (Exception ex)
                    {
                        return ApiError($"analyzer failed: {ex.Message.Trim()}");
                    }
                }

            case "log":
                {
                    var path = Log.Path;

                    if (path is null)
                    {
                        return ApiError("no log file");
                    }

                    var since = request.Query.TryGetValue("since", out var sinceText)
                        && long.TryParse(sinceText, out var parsed)
                        ? parsed
                        : 0;
                    request.Query.TryGetValue("match", out var match);
                    var max = request.Query.TryGetValue("max", out var maxText) && int.TryParse(maxText, out var cap)
                        ? Math.Clamp(cap, 1, 5000)
                        : 500;

                    // waitMs turns the log into something a probe can AWAIT. Without it every
                    // test that cares about an event sleeps a guessed interval and greps, which
                    // is slow when the guess is generous and flaky when it is not - the whole
                    // sleep-and-hope class of harness bug. With it, "wait until the log says the
                    // module was written, or three seconds pass" is one request that returns the
                    // moment it is true.
                    var waitMs = request.Query.TryGetValue("waitMs", out var waitText)
                        && int.TryParse(waitText, out var waited)
                        ? Math.Clamp(waited, 0, 30000)
                        : 0;

                    var deadline = Environment.TickCount64 + waitMs;

                    while (true)
                    {
                        var (lines, next) = ReadLogSlice(path, since, match, max);

                        if (lines.Count > 0 || Environment.TickCount64 >= deadline)
                        {
                            return ApiServer.ApiReply.Json(
                                System.Text.Json.JsonSerializer.Serialize(
                                    new DebugLogReply([.. lines], next),
                                    DebugJsonContext.Default.DebugLogReply
                                )
                            );
                        }

                        Thread.Sleep(100);
                    }
                }

            case "messages":
                {
                    var last = request.Query.TryGetValue("last", out var lastText)
                        && int.TryParse(lastText, out var parsed)
                        ? Math.Clamp(parsed, 1, 200)
                        : 50;
                    var rows = WebView.WebView2Surface.MessageTap
                        .Snapshot(last)
                        .Select(
                            entry => new DebugMessageRow(
                                entry.Seq,
                                entry.At,
                                entry.Surface,
                                entry.Direction,
                                entry.Text
                            )
                        )
                        .ToArray();
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugMessagesReply(rows),
                            DebugJsonContext.Default.DebugMessagesReply
                        )
                    );
                }

            case "capture":
                {
                    request.Query.TryGetValue("window", out var which);

                    // `form` is a RUNNING form, matched on caption like the userform close - the one
                    // picture of a designer's work nothing in the object model can answer for, since
                    // MSForms draws windowless and the designer's collection describes the stored
                    // form rather than the one on screen.
                    request.Query.TryGetValue("caption", out var wantedCaption);
                    var target = which switch
                    {
                        "palette" => _browserPalette?.Handle ?? 0,
                        "form" => DialogWatch.RunningFormHandle(wantedCaption),
                        _ => _frame
                    };

                    if (which == "form" && target == 0)
                    {
                        return ApiError(
                            wantedCaption is { Length: > 0 }
                                ? $"no running form whose caption holds '{wantedCaption}'"
                                : "no form is running"
                        );
                    }

                    var bytes = DebugCapture.CaptureBmp(target);

                    if (bytes is null)
                    {
                        return ApiError($"window {which ?? "frame"} would not render");
                    }

                    // With a selector, the picture is cut down to that element. A whole frame is
                    // a big image in which a 54-pixel drop zone cannot be seen, and a surface
                    // built by reading numbers rather than looking at it is built with one eye
                    // shut (2026-08-06). The page says where the element is; the crop is here,
                    // because the pixels are here.
                    if (request.Query.TryGetValue("selector", out var cropSelector) && cropSelector.Length > 0)
                    {
                        var pad = request.Query.TryGetValue("pad", out var padText)
                            && int.TryParse(padText, out var asked)
                            ? Math.Clamp(asked, 0, 200)
                            : 8;

                        var where = RunPageScript(
                            $$"""
                        (function () {
                          var element = document.querySelector({{JsonString(cropSelector)}});
                          if (!element) { return null; }
                          var box = element.getBoundingClientRect();
                          // Page coordinates plus the browser's own origin on screen: the
                          // page cannot see where its window is, so the host adds that.
                          return {
                            x: Math.round(box.x), y: Math.round(box.y),
                            w: Math.round(box.width), h: Math.round(box.height)
                          };
                        })()
                        """,
                            which,
                            4000
                        );

                        if (where.Error is not null || where.Result.Trim() is "null" or "")
                        {
                            return ApiError($"nothing matches {cropSelector} on that surface");
                        }

                        try
                        {
                            using var box = System.Text.Json.JsonDocument.Parse(where.Result);
                            var x = box.RootElement
                                .GetProperty("x")
                                .GetInt32();
                            var y = box.RootElement
                                .GetProperty("y")
                                .GetInt32();
                            var w = box.RootElement
                                .GetProperty("w")
                                .GetInt32();
                            var h = box.RootElement
                                .GetProperty("h")
                                .GetInt32();

                            // The page's coordinates are relative to the BROWSER's client area,
                            // which sits at the surface's own origin inside the frame.
                            var origin = SurfaceOriginInFrame(which);
                            var cropped = DebugCapture.CropBmp(
                                bytes,
                                0,
                                0,
                                origin.X + x - pad,
                                origin.Y + y - pad,
                                w + pad * 2,
                                h + pad * 2
                            );

                            return cropped is null
                                ? ApiError($"{cropSelector} is not on screen")
                                : new ApiServer.ApiReply("image/bmp", cropped);
                        }

                        catch (Exception ex)
                        {
                            return ApiError($"the element's box could not be read ({ex.GetType().Name})");
                        }
                    }

                    return new ApiServer.ApiReply("image/bmp", bytes);
                }

            /*
             * THE OUTCOME, not the request.
             *
             * This posted the line to the host thread and answered `{ran: true}` without waiting,
             * so a caller learned that the evaluation had been ASKED FOR and nothing else. What
             * the expression came to, and whether it failed, went only to the page. That is why
             * the Immediate window had a route and no suite: nothing could read what it said.
             *
             * The same rule the rest of this door already follows. `closeActive` reports whether
             * the tab actually closed rather than that a close was requested; `compile` answers
             * the errors as data rather than leaving them on screen. A route that reports its own
             * invocation is a route that cannot be asserted on.
             *
             * Waits, therefore, and answers the evaluator's own verdict. Without `text` it READS
             * instead: the whole window as it stands, which is the other half nobody had.
             */
            case "immediate":
                {
                    var surface = _editorSurface;

                    if (surface is null)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    request.Query.TryGetValue("text", out var text);

                    if (string.IsNullOrEmpty(text))
                    {
                        string readText;

                        if (Environment.CurrentManagedThreadId == _hostThreadId)
                        {
                            readText = _immediateReader?.Text() ?? string.Empty;
                        }

                        else
                        {
                            var done = new TaskCompletionSource<string>(
                                TaskCreationOptions.RunContinuationsAsynchronously
                            );

                            if (!surface.RunOnHostThread(() =>
                                {
                                    try
                                    {
                                        done.TrySetResult(_immediateReader?.Text() ?? string.Empty);
                                    }

                                    catch
                                    {
                                        done.TrySetResult(string.Empty);
                                    }
                                }))
                            {
                                return ApiError("The host thread is not available.");
                            }

                            if (!done.Task.Wait(WaitMilliseconds(request, 5000)))
                            {
                                return ApiError("The host thread did not answer in time.");
                            }

                            readText = done.Task.Result;
                        }

                        return ApiServer.ApiReply.Json(
                            System.Text.Json.JsonSerializer.Serialize(
                                new DebugImmediateReply(false, readText, false),
                                DebugJsonContext.Default.DebugImmediateReply
                            )
                        );
                    }

                    // THE PANEL'S WAY IN AS WELL, since a line that would not compile cut the page off
                    // from the host while this route went on working (#30). One path, in
                    // AddInSession.Immediate.cs, so what the door answers and what the panel shows
                    // cannot drift apart again.
                    var evaluated = EvaluateImmediateAway(text, ImmediateCaller.Door, WaitMilliseconds(request, 15000));
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugImmediateReply(evaluated.Ran, evaluated.Text, evaluated.Failed),
                            DebugJsonContext.Default.DebugImmediateReply
                        )
                    );
                }

            case "locals":
                {
                    // Straight from the reader thread's published snapshot: an immutable record
                    // behind a volatile read, safe from any thread, and exactly what the panel
                    // renders. The first landing kept mirror fields; the thread made them
                    // unnecessary.
                    var snapshot = _ghostReaders?.Locals;

                    if (snapshot is not null && IsStaleFrameLocalsSnapshot(snapshot))
                    {
                        snapshot = null;
                    }

                    var context = EffectiveLocalsContext(snapshot);
                    var rows = snapshot is null ? [] : SurfaceLocals(snapshot, context);

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugLocalsReply(context, rows),
                            DebugJsonContext.Default.DebugLocalsReply
                        )
                    );
                }

            case "watches":
                {
                    var reading = _ghostReaders?.Watches;
                    var rows = reading is null ? [] : SurfaceWatches(reading);
                    var stopped = _inBreak;
                    var context = stopped
                        ? EffectiveLocalsContext(_ghostReaders?.Locals, allowWhenSnapshotEmpty: true)
                        : null;

                    // _inBreak is written on the host thread; a bool read is atomic and a poll
                    // tick of staleness is the nature of this api.
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugWatchesReply(stopped, rows, context),
                            DebugJsonContext.Default.DebugWatchesReply
                        )
                    );
                }

            case "problems":
                {
                    // The findings list is replaced whole, never mutated, so a reference read from
                    // this thread sees a complete edition. The attribute annotations' own findings
                    // join it, as they do on the surface.
                    var held = _findings
                        .Concat(AttributeFindings())
                        .ToList();
                    request.Query.TryGetValue("module", out var onlyModule);
                    request.Query.TryGetValue("project", out var onlyProject);
                    var rows = held
                        .Where(
                            finding => (string.IsNullOrEmpty(onlyModule)
                                || string.Equals(finding.Module, onlyModule, StringComparison.OrdinalIgnoreCase))
                                && (string.IsNullOrEmpty(onlyProject)
                                    || string.Equals(finding.Project, onlyProject, StringComparison.OrdinalIgnoreCase)
                                    || string.Equals(
                                        DisplayFromProjectId(finding.Project),
                                        onlyProject,
                                        StringComparison.OrdinalIgnoreCase
                                    ))
                        )
                        .Select(
                            finding => new DebugFindingRow(
                                finding.Module,
                                finding.StartLine,
                                finding.StartColumn,
                                finding.Severity,
                                finding.Code ?? string.Empty,
                                finding.Message,
                                finding.Tag,
                                DisplayFromProjectId(finding.Project),
                                finding.Project
                            )
                        )
                        .ToArray();
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugProblemsReply(rows),
                            DebugJsonContext.Default.DebugProblemsReply
                        )
                    );
                }

            case "drainfinalizers":
                {
                    /*
                     * MAKES A LEAKED WRAPPER FAIL NOW, WHERE IT CAN BE ATTRIBUTED.
                     *
                     * A COM wrapper nothing disposed is released by the FINALIZER thread, and for
                     * the editor's objects that is an access violation the runtime cannot throw: it
                     * FailFasts, and Excel goes with it. The damage arrives whenever a collection
                     * happens to run, which is minutes after whatever created the wrapper and in a
                     * stack that names nothing about it. Three crashes on 2026-08-07 and two more on
                     * 2026-08-08 were all read as unrelated because of that delay.
                     *
                     * This collapses the delay. Run an operation, call this, and if the host dies
                     * then THAT operation created the wrapper. It is the bisecting tool the previous
                     * hunts did not have.
                     *
                     * NOT A LEAK COUNTER, and the distinction is the whole reason the last attempt at
                     * a `gc` route was deleted: that one reported a clean bill of health while 8,734
                     * wrappers were pending, because it measured the heap rather than the outcome.
                     * This measures the OUTCOME - the host is alive afterwards, or it is not - and
                     * says nothing else. `stats.comWrappersLive` is still where a count comes from.
                     */
                    var before = Com.ComRuntime.WrappersLive;
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugDrainReply(
                                WrappersLiveBefore: before,
                                WrappersLiveAfter: Com.ComRuntime.WrappersLive,
                                Survived: true
                            ),
                            DebugJsonContext.Default.DebugDrainReply
                        )
                    );
                }
#if DEBUG
            case "session" when request.Query.TryGetValue("action", out var sessionAction):
                {
                    // The one lifecycle a developer meets and no test could reach: a shutdown begun
                    // and then cancelled. OnBeginShutdown stops the session before the host's save
                    // prompt appears, and pressing Cancel there leaves the host running with the
                    // add-in a corpse - the field failure of 2026-08-02. The watchdog is the guard,
                    // and until now it could only be exercised by closing Excel by hand.
                    if (sessionAction != "cancelledShutdown")
                    {
                        return ApiError($"unknown action {sessionAction}; use cancelledShutdown");
                    }

                    var surface = _editorSurface;

                    if (surface is null)
                    {
                        return ApiError("the surface is not up; there is nothing to tear down");
                    }

                    // RESPOND FIRST, TEAR DOWN AFTER, and the order is the whole trick. Triggering
                    // the shutdown inline would run Stop(), which disposes the very ApiServer
                    // writing this reply, so the client would see a dropped connection instead of an
                    // answer. The reply goes out here; a short pool-thread delay lets it flush, and
                    // only then is BeginSimulatedShutdown posted to the HOST thread, where it must
                    // run. The editor frame stays standing, so the watchdog reads a cancelled
                    // shutdown and revives the session - a fresh ApiServer on a fresh port with a
                    // fresh startedAt, rewritten into the discovery file, which is how the client
                    // reconnects. See lessons on the shutdown watchdog.
                    _ = System.Threading.Tasks.Task.Run(async () =>
                    {
                        await System.Threading.Tasks.Task.Delay(400);
                        surface.RunOnHostThread(() => XlideAddIn.Current?.BeginSimulatedShutdown());
                    });

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugCommandReply(
                                true,
                                0,
                                "the session will stop and revive; reconnect by re-reading "
                                    + "xlide-api-<pid>.json, whose port and startedAt the revived session rewrites"
                            ),
                            DebugJsonContext.Default.DebugCommandReply
                        )
                    );
                }
#endif
            case "history":
                {
                    // The session as a script. After a live investigation the useful sequence is
                    // normally reconstructed from a scrollback and gets a step wrong; this hands
                    // it back ready to run, so a bug found by hand becomes a probe by copying.
                    var requests = ApiServer.Requests();
                    var script = new System.Text.StringBuilder();
                    script.AppendLine("# Replay of a xlide api session. Point it at a live instance:");
                    script.AppendLine("#   $api = \"http://127.0.0.1:PORT/TOKEN\"");

                    foreach (var line in requests)
                    {
                        var space = line.IndexOf(' ', StringComparison.Ordinal);
                        var verb = line[..space];
                        var rest = line[(space + 1)..];
                        script.AppendLine(
                            verb == "POST"
                                ? $"Invoke-RestMethod \"$api/{rest}\" -Method Post -TimeoutSec 20"
                                : $"Invoke-RestMethod \"$api/{rest}\" -TimeoutSec 20"
                        );
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugHistoryReply(requests, script.ToString(), ApiServer.RouteCosts()),
                            DebugJsonContext.Default.DebugHistoryReply
                        )
                    );
                }

            case "assert" when request.Query.TryGetValue("that", out var claim) && claim.Length > 0:
                {
                    // A probe's expectation, stated once and waited on. Every check written here
                    // so far has been the same four lines - poll a route, read a field, compare,
                    // give up eventually - and each rewrite is a chance to sleep instead of wait
                    // or to swallow the answer. The named claims are the ones the harness keeps
                    // needing; anything more specific belongs in eval or a real test.
                    var timeout = request.Query.TryGetValue("timeoutMs", out var timeoutText)
                        && int.TryParse(timeoutText, out var wanted)
                        ? Math.Clamp(wanted, 0, 60000)
                        : 10000;
                    request.Query.TryGetValue("value", out var expected);

                    // A NAME THAT IS NOT A CLAIM IS AN ERROR, not a claim that has yet to come true.
                    // Polled like one it took the full timeout and then answered in the same shape a
                    // real failure answers in, so a typo read as the product being broken and cost ten
                    // seconds per occurrence while it did. `bench` and `trip` both refuse an unknown
                    // argument outright; this does the same.
                    if (Array.IndexOf(KnownClaims, claim) < 0)
                    {
                        return ApiError($"unknown claim {claim}; known claims are {string.Join(", ", KnownClaims)}");
                    }

                    var deadline = Environment.TickCount64 + timeout;
                    string? saw = null;
                    var held = false;

                    while (true)
                    {
                        (held, saw) = EvaluateClaim(claim, expected);

                        if (held || Environment.TickCount64 >= deadline)
                        {
                            break;
                        }

                        Thread.Sleep(150);
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugAssertReply(held, claim, expected ?? "(none)", saw ?? "(nothing)"),
                            DebugJsonContext.Default.DebugAssertReply
                        )
                    );
                }

            case "journal":
                {
                    // Everything a bug report needs, in one request, because evidence gathered
                    // six requests apart is evidence of six different moments - and because the
                    // moment worth capturing is usually the one already passing. State, the
                    // dialogs standing, the counters, the recent log, and the last page traffic,
                    // all read as close together as this door can manage.
                    var lines = request.Query.TryGetValue("lines", out var linesText)
                        && int.TryParse(linesText, out var wanted)
                        ? Math.Clamp(wanted, 1, 2000)
                        : 200;

                    var logLines = Log.Path is { } journalPath
                        ? ReadLogSlice(journalPath, TailOffset(journalPath, lines), null, lines).Lines
                        : [];

                    var (placementSamples, marshalSamples) = PerfCounters.Samples();
                    var messages = WebView.WebView2Surface.MessageTap
                        .Snapshot(40)
                        .Select(
                            entry => new DebugMessageRow(
                                entry.Seq,
                                entry.At,
                                entry.Surface,
                                entry.Direction,
                                entry.Text
                            )
                        )
                        .ToArray();

                    // The session facts need the host thread, and the whole point of a journal is
                    // that it still says something when that thread is busy - so a failure there
                    // is reported inside the journal rather than instead of it.
                    string? sessionState = null;

                    if (_editorSurface is { } journalHost)
                    {
                        var stateCrossing = CrossToHost(journalHost, () =>
                        {
                            try
                            {
                                sessionState = AnswerDebugRequestOnHost(new ApiServer.ApiRequest("state", request.Query, string.Empty));
                            }

                            catch (Exception ex)
                            {
                                sessionState = $"{{\"error\":\"{ex.GetType().Name}\"}}";
                            }
                        });

                        if (!stateCrossing.Answered)
                        {
                            sessionState = null;
                        }
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugJournalReply(
                                CapturedAt: DateTime.Now.ToString("O"),
                                Pid: Environment.ProcessId,
                                State: sessionState ?? "(the host thread did not answer)",
                                HeartbeatAgeMs: PerfCounters.HeartbeatAgeMs,
                                Dialogs:
                                [
                                    .. DialogWatch
                                        .Dialogs()
                                        .Select(
                                            row => new DebugDialogRow(
                                                row.Window,
                                                row.Caption,
                                                row.Text,
                                                row.Buttons,
                                                row.Enabled
                                            )
                                        )
                                ],
                                PlacementMs: placementSamples,
                                MarshalMs: marshalSamples,
                                Messages: messages,
                                Log: [.. logLines]
                            ),
                            DebugJsonContext.Default.DebugJournalReply
                        )
                    );
                }

            case "perf":
                {
                    // Raw recent durations, so a probe can compute a median and a p95 rather
                    // than reason from a running maximum that one outlier owns forever.
                    var (placementSamples, marshalSamples) = PerfCounters.Samples();

                    // reset=1 forgets the analyzer figures, so an experiment measures what it
                    // provokes rather than everything since the editor opened. Session start is
                    // the wrong window for "is THIS change slow".
                    if (Flag(request, "reset"))
                    {
                        // BOTH, because this reply carries both. Resetting only the engine's figures
                        // left every other number in it describing a different stretch of time, with
                        // nothing saying which - see PerfCounters.Reset.
                        EngineCounters.Reset();
                        PerfCounters.Reset();
                    }

                    var (engineMethods, engineSlowest, engineWindow) = EngineCounters.Snapshot();
                    var (
                        hostReadCount,
                        hostReadChars,
                        hostReadFull,
                        hostReadSkipped,
                        hostReadSamples
                    ) = PerfCounters.HostReadSnapshot();
                    _ = hostReadCount;
                    var (publishCount, publishSamples) = PerfCounters.PublishSnapshot();
                    var (editCount, editSamples) = PerfCounters.EditSnapshot();
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugPerfReply(
                                placementSamples,
                                marshalSamples,
                                PerfCounters.HeartbeatAgeMs,
                                engineMethods,
                                engineSlowest,
                                engineWindow,
                                hostReadSamples,
                                hostReadChars,
                                hostReadFull,
                                hostReadSkipped,
                                publishSamples,
                                publishCount,
                                editSamples,
                                editCount
                            ),
                            DebugJsonContext.Default.DebugPerfReply
                        )
                    );
                }
        }

        return null;
    }
}
