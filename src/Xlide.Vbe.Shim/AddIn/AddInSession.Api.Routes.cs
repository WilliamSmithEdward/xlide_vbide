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

/// <summary>
/// The xlide api: the session's side of the local HTTP door.
///
/// SPLIT OFF AS A PARTIAL RATHER THAN REWRITTEN. Nothing here changed in the move. It lived in
/// AddInSession.cs, where two of its methods - the route switch and the on-host route switch - ran
/// to 1,407 and 1,019 lines and were, between them, 22% of a 10,784-line file that was itself 21%
/// of the product. The third longest member in that file is 223 lines, so the bulk was not spread
/// out: it was here, and it is one concern.
///
/// It WAS all inside `#if DEBUG`, which is what made the split so clean: the region was already
/// contiguous. The gate is a RUNTIME one now (the owner, 2026-08-22: "let's just have one api...
/// but we just include what we call xlide api in the production build... but it's off by default
/// in production, so we're not duplicating code"). A shipped build carries every route here and
/// listens on none of them until someone turns the door on from the agent card.
/// </summary>
internal sealed partial class AddInSession
{
    private ApiServer.ApiReply AnswerApiRequest(ApiServer.ApiRequest request)
    {
        // Sweep FIRST, before the routes that answer without the host thread.
        //
        // The sweep used to sit below them, which read as "every request heals first" and was
        // not: dialogs, dismiss and guard all return before reaching it, and those are exactly
        // the routes a caller uses while something is standing. Armed and watching, the guard
        // therefore never ran once - fourteen seconds of polling with a modal on screen and an
        // empty cleared list (2026-08-07).
        //
        // The heartbeat is no help here and this is why it cannot be the trigger: a VBA modal
        // PUMPS messages, so the host thread kept answering in under 140ms the whole time it was
        // blocked. What is standing is the only evidence that something is standing.
        ClearDialogsWeRaised();

        // THE HOST-FREE ROUTES ANSWER THEIR OWN REFUSALS. assert and dismiss exist precisely so
        // a caller can get an answer while a modal owns the host thread - and their argument
        // guards sat on their switch cases, so a call with a missing argument fell out of the
        // switch and was marshalled to the very thread these routes exist to avoid: dismiss
        // with no button, made while a dialog stood, timed out instead of saying "button?".
        // The refusal happens here, before the switch, on the pool thread (the audit's B19).
        // guard needs no twin: its case carries no argument guard, so it always answers.
        if (
            request.Route == "assert"
            && !(request.Query.TryGetValue("that", out var assertClaim) && assertClaim.Length > 0)
        )
        {
            return ApiError($"assert needs that=<claim>; known claims are {string.Join(", ", KnownClaims)}");
        }

        if (
            request.Route == "dismiss"
            && !(request.Query.TryGetValue("button", out var dismissButton) && dismissButton.Length > 0)
        )
        {
            return ApiError("dismiss needs button=<label>, and takes caption=<title> to pick between dialogs");
        }

        // EXPORT FLUSHES THE DESIGNERS FIRST (the owner, 2026-08-19): the designer's document
        // is the transaction log and the form only catches up on a save, so an export that
        // skipped the save shipped the LAST save - the same bug Run had, fixed by the same
        // rule. Pool-side because applying needs the page to pump; the sync dialog's own path
        // makes the same call page-side before it sends. A page that is not up has no dirty
        // designers, so a failed script is a clean continue - and a document that REFUSES to
        // apply stops the export and says why, exactly as it stops a run.
        if (
            request.Route == "sync"
            && request.Query.TryGetValue("direction", out var syncFlushDirection)
            && string.Equals(syncFlushDirection, "export", StringComparison.OrdinalIgnoreCase)
        )
        {
            var flushed = RunPageScript("window.xlideUi.act('designerSaveDirty', {})", null, 20000);

            if (flushed.Error is null && FlushRefusal(flushed.Result) is { } refusal)
            {
                return ApiError($"the export did not run: a designer document refuses to apply - {refusal}");
            }
        }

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
                    var rows = snapshot is null ? [] : SurfaceLocals(snapshot);

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugLocalsReply(snapshot?.Context, rows),
                            DebugJsonContext.Default.DebugLocalsReply
                        )
                    );
                }

            case "watches":
                {
                    var reading = _ghostReaders?.Watches;
                    var rows = reading is null ? [] : new SurfaceWatchRow[reading.Count];

                    for (var i = 0; i < rows.Length; i++)
                    {
                        var row = reading![i];
                        rows[i] = new SurfaceWatchRow(row.Expression, row.Value, row.Type, row.Context);
                    }

                    // _inBreak is written on the host thread; a bool read is atomic and a poll
                    // tick of staleness is the nature of this api.
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugWatchesReply(_inBreak, rows),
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

            case "ui":
                {
                    // The surface as the PAGE describes it: tabs with the labels the strip drew,
                    // the tree's expansion, which panes and dialogs are up, what has not arrived
                    // yet, where the caret is.
                    //
                    // The page answers because the page knows. Every earlier version of this
                    // question was a querySelectorAll written fresh in whichever probe was asking,
                    // and a scraped row cannot tell "collapsed" from "rendered wrong" - the render
                    // being stale is the defect worth catching, and scraping it measures the wrong
                    // half. See ui/editor/src/devsurface.ts.
                    // line/column, or word, adds the `at` field: what is painted at that position
                    // and what squiggles cover it. Asked for by argument rather than always, because
                    // reading the rendered span means touching the DOM for a line that may not be on
                    // screen, and most callers want the surface rather than one word of it.
                    request.Query.TryGetValue("line", out var atLine);
                    request.Query.TryGetValue("column", out var atColumn);
                    request.Query.TryGetValue("word", out var atWord);

                    var arguments = string.IsNullOrEmpty(atWord)
                        ? $"{(int.TryParse(atLine, out var l) ? l : 0)}, {(int.TryParse(atColumn, out var c) ? c : 1)}"
                        : $"null, null, {System.Text.Json.Nodes.JsonValue.Create(atWord)!.ToJsonString()}";

                    var ui = RunPageScript($"window.xlideUi.state({arguments})", null, WaitMilliseconds(request, 5000));
                    return PageReply(ui);
                }

            case "act" when request.Query.TryGetValue("do", out var actionName) && actionName.Length > 0:
                {
                    // The surface DRIVEN, through the methods a click reaches rather than through
                    // synthesised events. The tab close box is why: it arms at pointerdown and
                    // fires at pointerup, so `element.click()` on it does nothing, silently, and a
                    // probe written that way reports a working feature broken (2026-08-07).
                    //
                    // Arguments ride as query values and arrive as strings; the page coerces them.
                    var arguments = new System.Text.Json.Nodes.JsonObject();

                    foreach (var (key, value) in request.Query)
                    {
                        if (key is not ("do" or "token" or "waitMs"))
                        {
                            arguments[key] = value;
                        }
                    }

                    var quotedName = System.Text.Json.Nodes.JsonValue
                        .Create(actionName)!
                        .ToJsonString();
                    var act = RunPageScript(
                        $"window.xlideUi.act({quotedName}, {arguments.ToJsonString()})",
                        null,
                        WaitMilliseconds(request, 8000)
                    );

                    return PageReply(act);
                }

            case "eval" when request.Body.Length > 0 || request.Query.ContainsKey("script"):
                {
                    // The page's own DOM, asked directly: the questions that are one line ("how
                    // many tabs does the strip show?", "is the empty view up?") answered without
                    // a DevTools client. Pixels cannot answer those, and this needs no protocol.
                    //
                    // `ui` above answers most of them now, and better. Reach for this when the
                    // question is genuinely new; if it gets asked twice, it belongs in devsurface.
                    var script = request.Body.Length > 0 ? request.Body : request.Query["script"];
                    request.Query.TryGetValue("surface", out var which);

                    var run = RunPageScript(script, which, WaitMilliseconds(request, 5000));
                    return PageReply(run);
                }

            case "await" when request.Body.Length > 0 || request.Query.ContainsKey("script"):
                {
                    // A condition, waited for IN the page rather than by a caller looping over
                    // eval. Every such loop was a round trip per tick and a sleep chosen by
                    // guess; the ones written during the workspace work raced the thing they
                    // were watching more than once (2026-08-06). One request, one answer, and
                    // the elapsed time says whether the condition was already true or arrived.
                    var predicate = request.Body.Length > 0 ? request.Body : request.Query["script"];
                    request.Query.TryGetValue("surface", out var awaitSurface);
                    var budget = WaitMilliseconds(request, 10000);

                    // The predicate is compiled to a function ONCE, here, while this script is
                    // still the browser's own synchronous evaluation - which the page's content
                    // policy exempts. Evaluating a string from inside a later timer callback is
                    // not exempt and is refused outright ("unsafe-eval is not an allowed
                    // source"), so a waiter that eval'd per tick never ran its predicate at all
                    // and reported every condition as unmet (2026-08-06).
                    var waiter = $$"""
                    (function () {
                      var test;
                      try {
                        test = (0, eval)("(function () { return (" + {{JsonString(predicate)}} + "); })");
                      } catch (error) {
                        return Promise.resolve({ met: false, elapsedMs: 0,
                          detail: "the predicate would not compile: " + String((error && error.message) || error) });
                      }

                      var deadline = Date.now() + {{budget}};
                      var started = Date.now();
                      return new Promise(function (resolve) {
                        (function tick() {
                          var met = false;
                          var detail = "";
                          try {
                            var value = test();
                            met = !!value;
                            detail = met ? "" : String(value);
                          } catch (error) {
                            detail = String((error && error.message) || error);
                          }
                          if (met || Date.now() > deadline) {
                            resolve({ met: met, elapsedMs: Date.now() - started, detail: detail });
                            return;
                          }
                          setTimeout(tick, 60);
                        })();
                      });
                    })()
                    """;

                    // The page's own deadline expires first; the transport's is the backstop for
                    // a page that stopped running timers at all.
                    var awaited = RunPageScript(waiter, awaitSurface, budget + 4000);

                    if (awaited.Error is { } awaitError)
                    {
                        return ApiError(awaitError);
                    }

                    var met = false;
                    var elapsed = 0;
                    var detail = string.Empty;

                    try
                    {
                        using var parsed = System.Text.Json.JsonDocument.Parse(awaited.Result);
                        met = parsed.RootElement.TryGetProperty("met", out var metValue)
                            && metValue.ValueKind == System.Text.Json.JsonValueKind.True;
                        elapsed = parsed.RootElement.TryGetProperty("elapsedMs", out var elapsedValue)
                            && elapsedValue.TryGetInt32(out var ms)
                            ? ms
                            : 0;
                        detail = parsed.RootElement.TryGetProperty("detail", out var detailValue)
                            ? detailValue.GetString() ?? string.Empty
                            : string.Empty;
                    }

                    catch (Exception ex)
                    {
                        detail = $"the page's answer could not be read ({ex.GetType().Name})";
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugAwaitReply(met, elapsed, detail),
                            DebugJsonContext.Default.DebugAwaitReply
                        )
                    );
                }

            case "console":
                {
                    // What the page said to itself. Only UNCAUGHT errors reach the shim log -
                    // deliberately, because forwarding every line would drown it - so a warning
                    // or a console.error the page handled is invisible without a DevTools client
                    // attached, which is exactly the situation during a live test. The ring is
                    // installed at page ready and read here.
                    var last = request.Query.TryGetValue("last", out var lastText)
                        && int.TryParse(lastText, out var asked)
                        ? Math.Clamp(asked, 1, 500)
                        : 100;

                    var read = RunPageScript(
                        $$"""
                    (function () {
                      var ring = window.__xlideConsole;
                      if (!ring) { return { installed: false, lines: [] }; }
                      return { installed: true, lines: ring.slice(-{{last}}) };
                    })()
                    """,
                        null,
                        4000
                    );

                    return read.Error is { } consoleError
                        ? ApiError(consoleError)
                        : ApiServer.ApiReply.Json(read.Result);
                }

            case "inspect" when request.Query.TryGetValue("selector", out var selector) && selector.Length > 0:
                {
                    // What the page actually has, where it is, and - with `styles` - what those
                    // properties computed to, plus WHICH RULES claimed them.
                    //
                    // The rule list is the point. This page shares a document with a large
                    // bundled stylesheet, and a structural class of ours (`.row` on a split
                    // container) silently inherited `align-items: baseline` from an unrelated
                    // rule, collapsing every cell to its tab strip's height. It read as a flex
                    // bug in our own code and took an hour; the loop that finally found it -
                    // walk every stylesheet, keep the rules this element matches - is this
                    // route (2026-08-06).
                    request.Query.TryGetValue("styles", out var wanted);
                    var withRules = Flag(request, "rules");
                    var cap = request.Query.TryGetValue("max", out var maxText) && int.TryParse(maxText, out var asked)
                        ? Math.Clamp(asked, 1, 50)
                        : 10;

                    var inspect = $$"""
                    (function () {
                      var found = [].slice.call(document.querySelectorAll({{JsonString(selector)}}));
                      var wanted = {{JsonString(wanted ?? string.Empty)}}
                        .split(",").map(function (one) { return one.trim(); }).filter(Boolean);

                      return {
                        selector: {{JsonString(selector)}},
                        matched: found.length,
                        elements: found.slice(0, {{cap}}).map(function (element) {
                          var box = element.getBoundingClientRect();
                          var computed = getComputedStyle(element);
                          var styles = {};
                          wanted.forEach(function (name) { styles[name] = computed.getPropertyValue(name); });

                          var rules = [];
                          if ({{(withRules ? "true" : "false")}}) {
                            var walkRules = function (list) {
                              for (var r = 0; r < list.length; r++) {
                                var rule = list[r];
                                if (rule.cssRules && rule.cssRules.length) {
                                  walkRules(rule.cssRules);
                                }
                                if (!rule.selectorText) { continue; }
                                var matches = false;
                                try { matches = element.matches(rule.selectorText); } catch (bad) { matches = false; }
                                if (!matches) { continue; }
                                // Only rules that speak to a property being asked about, or
                                // every matching rule when nothing was named.
                                if (wanted.length === 0) { rules.push(rule.selectorText); continue; }
                                for (var w = 0; w < wanted.length; w++) {
                                  if (rule.style.getPropertyValue(wanted[w])) {
                                    rules.push(rule.selectorText + " { " + wanted[w] + ": "
                                      + rule.style.getPropertyValue(wanted[w]) + " }");
                                  }
                                }
                              }
                            };
                            for (var s = 0; s < document.styleSheets.length; s++) {
                              var sheet = document.styleSheets[s];
                              var list;
                              try { list = sheet.cssRules; } catch (blocked) { continue; }
                              walkRules(list);
                            }
                          }

                          return {
                            tag: element.tagName.toLowerCase(),
                            id: element.id || "",
                            classes: element.className && element.className.toString ? element.className.toString() : "",
                            hidden: !!element.hidden || computed.display === "none",
                            x: Math.round(box.x), y: Math.round(box.y),
                            w: Math.round(box.width), h: Math.round(box.height),
                            styles: styles,
                            rules: rules
                          };
                        })
                      };
                    })()
                    """;

                    var inspected = RunPageScript(inspect, null, 5000);
                    return inspected.Error is { } inspectError
                        ? ApiError(inspectError)
                        : ApiServer.ApiReply.Json(inspected.Result);
                }

            case "bench" when request.Query.TryGetValue("what", out var what) && what.Length > 0:
                {
                    // Numbers for the things a developer feels, run enough times to have a
                    // shape. The counters elsewhere say what the host spent; this says what the
                    // SURFACE costs, which is where the risk moved when the workspace learned to
                    // split and dock.
                    var runs = request.Query.TryGetValue("n", out var runsText) && int.TryParse(runsText, out var count)
                        ? Math.Clamp(count, 1, 200)
                        : 20;

                    var body = what switch
                    {
                        // The live-model claim, measured: switching tabs should be page-local
                        // and free, where the old one-model surface paid a host round trip and
                        // a full document load for every switch.
                        "tabswitch" => """
                        var groups = window.xlideBridge.workspace;
                        var docs = window.xlideBridge.documents.all();
                        if (docs.length < 2) { return { detail: "needs two open documents", samples: [] }; }
                        var editor = groups.activeEditor();
                        var samples = [];
                        for (var i = 0; i < RUNS; i++) {
                          var target = docs[i % docs.length];
                          var model = window.xlideBridge.documents.get(target.module, target.project);
                          var began = performance.now();
                          editor.setModel(model);
                          editor.render(true);
                          samples.push(performance.now() - began);
                        }
                        return { detail: docs.length + " documents", samples: samples };
                        """,
                        // A full re-measure of every editor, which is what a splitter drag and
                        // every dock change costs.
                        "layout" => """
                        var editors = window.xlideBridge.workspace.editors();
                        var samples = [];
                        for (var i = 0; i < RUNS; i++) {
                          var began = performance.now();
                          editors.forEach(function (one) { one.layout(); });
                          samples.push(performance.now() - began);
                        }
                        return { detail: editors.length + " editor(s)", samples: samples };
                        """,
                        // Typing, as the editor sees it: an edit applied to the model and the
                        // page's own work to show it. The host's half is the write timer, which
                        // the log and the marshal counters already carry.
                        "type" => """
                        var editor = window.xlideBridge.workspace.activeEditor();
                        var model = editor.getModel();
                        if (!model) { return { detail: "no model", samples: [] }; }
                        var samples = [];
                        for (var i = 0; i < RUNS; i++) {
                          var began = performance.now();
                          model.pushEditOperations(null, [{
                            range: { startLineNumber: 1, startColumn: 1, endLineNumber: 1, endColumn: 1 },
                            text: "'x\n"
                          }], function () { return null; });
                          editor.render(true);
                          samples.push(performance.now() - began);
                        }
                        for (var u = 0; u < RUNS; u++) { model.undo(); }
                        return { detail: model.uri.toString(), samples: samples };
                        """,
                        _ => null
                    };

                    if (body is null)
                    {
                        return ApiError($"unknown benchmark {what}; try tabswitch, layout, or type");
                    }

                    var bench = RunPageScript(
                        $$"""
                    (function () {
                      var RUNS = {{runs}};
                      {{body}}
                    })()
                    """,
                        null,
                        Math.Max(15000, runs * 200)
                    );

                    if (bench.Error is { } benchError)
                    {
                        return ApiError(benchError);
                    }

                    var samples = new List<double>();
                    var detail = string.Empty;

                    try
                    {
                        using var parsed = System.Text.Json.JsonDocument.Parse(bench.Result);
                        detail = parsed.RootElement.TryGetProperty("detail", out var detailValue)
                            ? detailValue.GetString() ?? string.Empty
                            : string.Empty;

                        if (parsed.RootElement.TryGetProperty("samples", out var sampleValues))
                        {
                            foreach (var sample in sampleValues.EnumerateArray())
                            {
                                samples.Add(Math.Round(sample.GetDouble(), 3));
                            }
                        }
                    }

                    catch (Exception ex)
                    {
                        return ApiError($"the benchmark's answer could not be read ({ex.GetType().Name})");
                    }

                    if (samples.Count == 0)
                    {
                        return ApiError($"the benchmark ran nothing: {detail}");
                    }

                    return BenchReply(what, samples, detail);
                }

            case "trip" when request.Query.TryGetValue("what", out var tripWhat) && tripWhat.Length > 0:
                {
                    // What a person WAITS for, which is never one layer.
                    //
                    // `bench` times the page's own work and `perf` reports the host's, and both
                    // have looked healthy while the surface felt slow, because the cost was in
                    // neither: it was the crossing between them, which nothing measured. These
                    // are wall clock from asking to observable, taken here rather than on either
                    // side, so the door's own cost is inside the number.
                    //
                    // `pagecall` is the floor. Every other figure here contains it, and without
                    // it a 40ms feature and a 40ms door are the same reading.
                    //
                    // WHAT CANNOT BE MEASURED HERE, and it is a constraint on every route, not
                    // just this one: a route body runs ON THE HOST THREAD, and a web message
                    // posted to the page is delivered by that same thread's pump. So a body that
                    // posts and then waits to see the effect waits forever - the post cannot be
                    // delivered until the body returns. A caret trip written that way sat through
                    // four seconds per sample and reported that the caret never moved, while the
                    // identical sequence from OUTSIDE landed in 50ms on the first poll
                    // (2026-08-07). Thread.Sleep does not help: it yields the CPU and pumps
                    // nothing.
                    //
                    // RunPageScript survives this because ExecuteScript's answer comes back by a
                    // path the blocked thread still completes; PostWebMessageAsString does not.
                    // Anything of that second kind is measured ACROSS requests, in the client.
                    //
                    // A `hostcall` scenario lived here briefly and was worse than nothing. It called
                    // RunOnHostThread and timed the return, and RunOnHostThread ENQUEUES and sets a
                    // timer rather than waiting - so it reported 0.001ms and read as "reaching the
                    // host thread is free". The queued action could not have run anyway, for the
                    // reason above. The honest figure for that crossing is perf().marshalMs, which
                    // every api request already samples from the far side of it.
                    var tripRuns = request.Query.TryGetValue("n", out var tripRunsText)
                        && int.TryParse(tripRunsText, out var tripCount)
                        ? Math.Clamp(tripCount, 1, 50)
                        : 10;

                    var tripSamples = new List<double>();
                    var tripDetail = string.Empty;
                    var tripSurface = _editorSurface;

                    if (tripSurface is null)
                    {
                        return ApiError("no surface is up");
                    }

                    switch (tripWhat)
                    {
                        case "pagecall":
                            {
                                for (var run = 0; run < tripRuns; run++)
                                {
                                    var began = System.Diagnostics.Stopwatch.StartNew();
                                    var pinged = RunPageScript("1", null, 5000);
                                    began.Stop();

                                    if (pinged.Error is { } pageError)
                                    {
                                        return ApiError(pageError);
                                    }

                                    tripSamples.Add(Math.Round(began.Elapsed.TotalMilliseconds, 3));
                                }

                                tripDetail = "a script into the page and its answer back";
                                break;
                            }

                        default:
                            return ApiError(
                                $"unknown trip {tripWhat}; pagecall is the only one. Anything that has to "
                                    + "observe an effect delivered BY the host thread cannot be measured from in "
                                    + "here at all - see the note on this route - and belongs in the client, the "
                                    + "way tripCaret() does. For the cost of reaching the host thread, read "
                                    + "perf().marshalMs, which every api request already samples from the far side"
                            );
                    }

                    return BenchReply(tripWhat, tripSamples, tripDetail);
                }

            case "layout" when Flag(request, "reset"):
                {
                    ResetUiLayout();
                    // Putting the arrangement back. A probe that drags panes about is testing
                    // the right thing and leaving the wrong thing behind: the layout is
                    // persistent state, and clearing its storage key does not undo what the
                    // page already holds in memory. This resets and reloads in one request, so
                    // a probe's cleanup is one line that cannot half-work (2026-08-06).
                    var reset = $$"""
                    (function () {
                      try { localStorage.removeItem("xlide.docks.v1"); } catch (blocked) { }
                      try { localStorage.removeItem("xlide.scm.v1"); } catch (blocked) { }
                      try { localStorage.removeItem("xlide.workspace.v1"); } catch (blocked) { }
                      location.reload();
                      return "reset";
                    })()
                    """;

                    _ = RunPageScript(reset, null, 3000);

                    var restored = WaitForWorkspace(WaitMilliseconds(request, 20000));

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugCommandReply(restored, 0),
                            DebugJsonContext.Default.DebugCommandReply
                        )
                    );
                }

            case "layout":
                {
                    // The whole visible arrangement in one answer: which panes are docked where,
                    // which editor groups exist and what each shows, and the sizes. Built by
                    // hand out of a dozen ad-hoc evals while the layout was being written, which
                    // is the argument for it existing (2026-08-06).
                    var layout = RunPageScript(LayoutScript, null, 5000);
                    return layout.Error is { } layoutError
                        ? ApiError(layoutError)
                        : ApiServer.ApiReply.Json(layout.Result);
                }

            case "reload":
                {
                    // Reload the page and WAIT for it to come back, answering with the bundle it
                    // is now running. The manual version - reload, sleep a guess, hope - was run
                    // a dozen times in one afternoon, and a guess that is too short reports on
                    // the page that is going away (2026-08-06).
                    var reloadHost = _editorSurface;

                    if (reloadHost is null)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    var startedAt = Environment.TickCount64;
                    _ = RunPageScript("location.reload()", null, 2000);

                    // The budget runs from before the reload was posted, so the wait gets what is
                    // left of it rather than a fresh allowance.
                    var reloadBudget = WaitMilliseconds(request, 20000);
                    var ready = WaitForWorkspace(reloadBudget - (Environment.TickCount64 - startedAt));

                    var stamp = reloadHost.PageBuildStamp ?? "(none reported)";
                    var bundle = BundleBuiltUtc();
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugReloadReply(
                                ready,
                                (int)(Environment.TickCount64 - startedAt),
                                stamp,
                                bundle,
                                Stale: StampIsBehind(stamp, bundle)
                            ),
                            DebugJsonContext.Default.DebugReloadReply
                        )
                    );
                }

            case "dialogs":
                {
                    // No host thread anywhere in this route, deliberately: it answers while the
                    // editor is blocked, which is the only time it matters.
                    var rows = DialogWatch
                        .Dialogs()
                        .Select(row => new DebugDialogRow(row.Window, row.Caption, row.Text, row.Buttons, row.Enabled))
                        .ToArray();

                    // NOT drained here. `guard` owns the draining, and a read that emptied the list
                    // would make this route the reason the next caller sees nothing - the same class
                    // of problem it is here to expose. The last few are enough to tell "nothing
                    // opened" from "something opened and was taken away".
                    string[] cleared;

                    lock (_dialogGate)
                    {
                        cleared = [.. _guardCleared.TakeLast(5)];
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugDialogsReply(rows, PerfCounters.HeartbeatAgeMs, cleared),
                            DebugJsonContext.Default.DebugDialogsReply
                        )
                    );
                }

            case "compile":
                {
                    // Does this project compile, and if not, what does it say?
                    //
                    // Not just the menu command. A compile error is a MODAL, so running it and
                    // waiting on the host thread hangs the thread that raised it - which is how a
                    // probe left one standing for six minutes, and why the answer nobody could read
                    // was on screen the whole time (2026-08-07). The command is started and not
                    // waited for; the answering happens here, on the door's own thread, which is the
                    // only one still moving while a modal owns the editor.
                    if (_editorSurface is not { } compileSurface)
                    {
                        return ApiError("The editor is still starting. Try again in a moment.");
                    }

                    var standing = DialogWatch
                        .Dialogs()
                        .Select(row => row.Window)
                        .ToHashSet(StringComparer.Ordinal);
                    var command = VbeCommands.ForName("compile");
                    request.Query.TryGetValue("project", out var compileProjectAsked);

                    // Whether the command STARTED is a separate question from what it said, and the
                    // two used to collapse into one another: a greyed Compile item ran nothing, no
                    // dialog appeared because nothing had compiled, and the reply said the project
                    // compiled cleanly. The debugger suite reads this as its precondition, so a false
                    // pass here turns every check behind it into a test of the dialog guard.
                    //
                    // The outcome is written on the host thread and read on this one, and the gate is
                    // what orders the two. It is waited on AFTER the watch loop, never before: a
                    // compile error is a modal raised inside the command itself, so the host thread
                    // stays in there until the loop below answers it, and waiting first would be
                    // waiting for the thing the waiting prevents.
                    var ran = new TaskCompletionSource
                        < (VbeCommands.CommandRun Outcome, string? ProjectName)
                        > (TaskCreationOptions.RunContinuationsAsynchronously);
                    var queued = compileSurface.RunOnHostThread(
                        () =>
                        {
                            var outcome = VbeCommands.CommandRun.No("the command threw before answering");
                            string? compiledProjectName = null;
                            DispatchObject? previousActive = null;

                            try
                            {
                                if (!string.IsNullOrEmpty(compileProjectAsked))
                                {
                                    var targetId = ResolveNamedProject(compileProjectAsked, out var unknownProject);

                                    if (unknownProject is not null)
                                    {
                                        outcome = VbeCommands.CommandRun.No(unknownProject);
                                        return;
                                    }

                                    using var targetProject = FindProjectByDisplayName(targetId ?? compileProjectAsked);

                                    if (targetProject is null)
                                    {
                                        outcome = VbeCommands.CommandRun.No(
                                            $"no open project answers to '{compileProjectAsked}'"
                                        );
                                        return;
                                    }

                                    previousActive = _editor.GetObject("ActiveVBProject");
                                    _editor.SetObject("ActiveVBProject", targetProject);
                                    compiledProjectName = DisplayFromProjectId(
                                        ProjectReader.Identity(targetProject).Id
                                    );
                                }

                                else
                                {
                                    using var activeProject = _editor.GetObject("ActiveVBProject");
                                    compiledProjectName = activeProject is not null
                                        ? DisplayFromProjectId(ProjectReader.Identity(activeProject).Id)
                                        : DisplayFromProjectId(_shownProject);
                                }

                                outcome = ExecuteEditorCommand(command);
                            }

                            catch (Exception ex)
                            {
                                Log.Warn($"compile: failed ({ex.GetType().Name}: {ex.Message})");
                                outcome = VbeCommands.CommandRun.No(ex.Message);
                            }

                            finally
                            {
                                if (previousActive is not null)
                                {
                                    try
                                    {
                                        _editor.SetObject("ActiveVBProject", previousActive);
                                    }

                                    catch (Exception)
                                    {
                                        // Best-effort restoration; ignore if the host rejected switching back.
                                    }

                                    finally
                                    {
                                        previousActive.Dispose();
                                    }
                                }

                                ran.TrySetResult((outcome, compiledProjectName));
                            }
                        }
                    );

                    if (!queued)
                    {
                        return ApiServer.ApiReply.Json(
                            System.Text.Json.JsonSerializer.Serialize(
                                new DebugCompileReply(
                                    false,
                                    [],
                                    DisplayFromProjectId(_shownProject) ?? string.Empty,
                                    false,
                                    "the command never reached the host thread"
                                ),
                                DebugJsonContext.Default.DebugCompileReply
                            )
                        );
                    }

                    var said = new List<string>();
                    var settle = Environment.TickCount64 + WaitMilliseconds(request, 6000);

                    while (Environment.TickCount64 < settle)
                    {
                        // If the host thread already refused or failed to start Compile, no modal can
                        // arrive; exit early instead of sleeping out the full 6-second dialog budget.
                        if (ran.Task.IsCompleted && !ran.Task.Result.Outcome.Ran)
                        {
                            break;
                        }

                        Thread.Sleep(150);

                        foreach (var raised in DialogWatch.Dialogs())
                        {
                            if (standing.Contains(raised.Window))
                            {
                                continue;
                            }

                            said.Add(raised.Text.Length > 0 ? raised.Text : raised.Caption);
                            standing.Add(raised.Window);

                            // Read, then cleared. A compile error left on screen is the hang this
                            // route exists to stop happening.
                            var compileAnswer = DialogWatch.SafeAnswerFor(raised) ?? "OK";
                            DialogWatch.DismissWindow(raised.Window, compileAnswer);
                            Log.Info($"compile: \"{raised.Text}\" answered with {compileAnswer}");
                        }
                    }

                    // Set on the host thread the moment the command returns, so a wait that succeeds
                    // is also the barrier that makes `started` safe to read here. By now the loop has
                    // answered any modal the command raised, so this is short or already past.
                    var reachedTheHost = ran.Task.Wait(TimeSpan.FromSeconds(2));
                    var started = reachedTheHost
                        ? ran.Task.Result.Outcome
                        : VbeCommands.CommandRun.No("the host thread did not answer");
                    var compiledProject = reachedTheHost ? ran.Task.Result.ProjectName : null;
                    var startedOk = reachedTheHost && started.Ran;

                    // WHAT COMPILED MEANS. No dialog appeared within waitMs, and the command that
                    // would have raised one actually ran. It is not a positive report from the
                    // compiler, because the host has no such report to give: the editor answers a
                    // compile with a modal or with nothing at all. A caller that needs more than
                    // "nothing objected" should read `errors`, and one that needs to know the
                    // question was even asked should read `started`.
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugCompileReply(
                                startedOk && said.Count == 0,
                                [.. said],
                                compiledProject ?? DisplayFromProjectId(_shownProject) ?? string.Empty,
                                startedOk,
                                reachedTheHost ? started.Detail : "the command never reached the host thread"
                            ),
                            DebugJsonContext.Default.DebugCompileReply
                        )
                    );
                }

            case "type" when request.Body.Length > 0 || request.Query.ContainsKey("text"):
                {
                    // Types into the editor the way a person does, so the behaviour that only happens
                    // WHILE typing can be tested: smart Enter, comment continuation, auto-indent.
                    //
                    // Through the editor's own keyboard pipeline - `trigger("keyboard", "type")` -
                    // not by setting the text. Setting text goes around every handler that makes
                    // typing feel like anything, which means a probe that sets text is testing
                    // nothing this product does. \n is sent as a real Enter for the same reason: it
                    // is the keystroke the block layout hangs off.
                    var typing = request.Body.Length > 0 ? request.Body : request.Query["text"];

                    // Typed with GAPS, because typing has gaps.
                    //
                    // Smart Enter runs from a content-change listener and defers its own work to a
                    // microtask, the way the editor's auto-indent lands first. A script that types a
                    // newline and then the next line synchronously never lets that run, so the
                    // continuation is computed against a line that already has the next line on it -
                    // and the first version of this route reported that comment continuation was
                    // broken when it was not (2026-08-07). One turn of the loop between segments is
                    // the difference between typing and setting text.
                    var script = $$"""
                    (async function () {
                      var editor = window.xlideBridge.workspace.activeEditor();
                      editor.focus();
                      var settle = function () {
                        return new Promise(function (done) { setTimeout(done, 24); });
                      };

                      var text = {{JsonString(typing)}};
                      var parts = text.split("\n");

                      for (var i = 0; i < parts.length; i++) {
                        if (i > 0) {
                          editor.trigger("keyboard", "type", { text: "\n" });
                          await settle();
                        }
                        if (parts[i].length > 0) {
                          editor.trigger("keyboard", "type", { text: parts[i] });
                          await settle();
                        }
                      }

                      var at = editor.getPosition();
                      return JSON.stringify({
                        line: at ? at.lineNumber : null,
                        column: at ? at.column : null,
                        text: editor.getModel() ? editor.getModel().getValue() : null
                      });
                    })()
                    """;

                    var typed = RunPageScript(script, null, WaitMilliseconds(request, 8000));
                    return PageReply(typed);
                }

            case "mark" when request.Query.TryGetValue("text", out var marker) && marker.Length > 0:
                {
                    // A labelled line in the log, and the offset it landed at.
                    //
                    // Reading a log for what one step did means finding where that step began, and
                    // "scroll up until it looks like the right place" is how a session ends up
                    // reasoning about the wrong three seconds. A probe that marks its steps can ask
                    // for exactly the slice between two marks - `log({ since })` with the offset this
                    // hands back.
                    // The offset is taken BEFORE the marker is written, so reading from it returns
                    // the marker itself - a slice that starts with the words the caller chose is a
                    // slice they can be sure is theirs.
                    var at = Log.Path is { } logPath && File.Exists(logPath) ? new FileInfo(logPath).Length : 0;

                    Log.Info($"---- {marker} ----");

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugMarkReply(marker, at),
                            DebugJsonContext.Default.DebugMarkReply
                        )
                    );
                }

            case "guard":
                {
                    // No host thread here either: turning the guard on is exactly what a caller does
                    // when the host thread has already stopped answering.
                    if (request.Query.ContainsKey("on"))
                    {
                        // The fallback is what it already is, so an unreadable value leaves the guard
                        // alone rather than turning it off - this one governs whether dialogs are
                        // dismissed, and guessing "off" from a typo is the expensive direction.
                        _guardEverything = Flag(request, "on", _guardEverything);
                        Log.Info($"xlide api: the dialog guard is {(_guardEverything ? "on" : "off")}");
                    }

                    string[] cleared;

                    lock (_dialogGate)
                    {
                        cleared = [.. _guardCleared];

                        if (request.Query.ContainsKey("forget"))
                        {
                            _guardCleared.Clear();
                        }
                    }

                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugGuardReply(_guardEverything, cleared, DialogWatch.Dialogs().Length),
                            DebugJsonContext.Default.DebugGuardReply
                        )
                    );
                }

            case "dismiss" when request.Query.TryGetValue("button", out var button) && button.Length > 0:
                {
                    // Explicit, unlike the automatic guard: the caller names the button, so this
                    // one will press OK if asked. The guard's safe-button rule protects requests
                    // that never meant to open a dialog at all; a person asking by name knows.
                    request.Query.TryGetValue("caption", out var caption);
                    var dismissed = DialogWatch.Dismiss(caption, button);
                    return ApiServer.ApiReply.Json(
                        System.Text.Json.JsonSerializer.Serialize(
                            new DebugCommandReply(dismissed, 0),
                            DebugJsonContext.Default.DebugCommandReply
                        )
                    );
                }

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
                                projectId: referenceOwner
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

        var host = _editorSurface;

        if (host is null)
        {
            return ApiError("The editor is still starting. Try again in a moment.");
        }

        // The sweep already ran, at the top of this method, so every route heals - including the
        // ones that answer without the host thread and used to return before reaching it. A modal
        // this door raised earlier may still be standing, and waiting for a timeout to notice is
        // the wrong instrument: a VBA modal PUMPS messages, so marshaled work still runs and no
        // timeout ever comes (measured 2026-08-06 - state answered normally while the Macros
        // dialog owned the editor), while the developer is looking at a stuck editor throughout.

        // What was already standing before this request. Anything that appears while it is
        // in flight was raised BY it, and only those may be answered automatically: a dialog
        // the developer opened is theirs, and closing it under them would be worse than any
        // hang. See the timeout path below.
        //
        // TIMED, because this snapshot is on the critical path of every marshaled request and
        // it reads OTHER processes' windows. A cross-process window text read is a SendMessage
        // under the skin, and one aimed at a thread that is not pumping blocks the caller - so
        // this line, which needs no host thread in principle, can hold a request before it ever
        // reaches the queue. That is one of the two ways #12's freeze could keep the marshal
        // queue idle while `project` times out (measured: depth 0 and both queue ages climbing
        // in lockstep for 100+ seconds), and the trace below tells them apart.
        var snapshotBegan = Environment.TickCount64;
        var standingBefore = DialogWatch
            .Dialogs()
            .Select(row => row.Window)
            .ToHashSet(StringComparer.Ordinal);

        // Said BEFORE the request runs, so the watch an earlier request left behind knows the
        // dialog about to appear is spoken for. See _keepAskedAt.
        if (request.Query.ContainsKey("keep"))
        {
            System.Threading.Interlocked.Exchange(ref _keepAskedAt, Environment.TickCount64);
        }

        var snapshotMs = Environment.TickCount64 - snapshotBegan;

        // WHEN the crossing began, which is what the timeout trace compares the queue's enqueue
        // age against. Comparing the age against a BEFORE reading is the obvious thing and it is
        // wrong - ages grow with the clock, so after a three-second wait the age always exceeds
        // whatever was read first, and the trace reported "enqueued NO" for a request whose own
        // action was demonstrably queued and drained (caught by breaking it on purpose, 2026-08-29).
        // An enqueue that happened during this crossing has an age no larger than the crossing's
        // own elapsed time, which is true whatever the clock has done.
        var crossingBegan = Environment.TickCount64;

        // Probe the WebView2 boot black box off the STA thread before crossing for `doctor`,
        // because RunPageScriptOnce refuses when invoked directly on _hostThreadId.
        (
            string? Error,
            bool Asked
        )? preProbedPageError = null;

        if (
            request.Route == "doctor"
            && Environment.CurrentManagedThreadId != _hostThreadId
            && _editorSurface is { PageBuildStamp: null, FirstPageError: null }
        )
        {
            preProbedPageError = AskPageForItsError();
        }

        // The crossing samples PerfCounters.Marshal itself: every marshaled request doubles as
        // a probe of the host thread's responsiveness, and the stats route serves the sample.
        string? answer = null;
        var crossing = CrossToHost(
            host,
            () =>
            {
                // THE LANE'S OWN EYES. One work item that will not finish starves every request
                // behind it while the heartbeat ticks on - a door dark for four minutes was read
                // as "VBA is running your code" when the holder was a reload's teardown, and
                // nothing anywhere could name it (#12, chaos seed 2009959200). The route is
                // recorded while its work is ON the thread, `stats` serves it without needing
                // that thread, and a hold past five seconds writes itself into the log so a
                // post-mortem needs no live observer.
                _laneHolder = request.Route;
                System.Threading.Interlocked.Exchange(ref _laneHeldSince, Environment.TickCount64);

                try
                {
                    answer = AnswerDebugRequestOnHost(request, preProbedPageError);
                }

                catch (Exception ex)
                {
                    answer = HostError($"{ex.GetType().Name}: {ex.Message}");
                }

                finally
                {
                    var heldMs = Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince);

                    if (heldMs > 5000)
                    {
                        Log.Info($"marshal: '{request.Route}' held the host lane for {heldMs}ms");
                    }

                    _laneHolder = null;
                }
            }
        );

        // Whatever appeared while this request ran, the door raised - and the dangerous case
        // is the one that ANSWERS successfully and leaves a modal standing behind it: Run
        // with the caret outside a procedure returns "ran" and then opens the Macros dialog,
        // which owns the host thread from that moment on. Recording it here is what lets the
        // NEXT request heal instead of timing out forever.
        // Keep and sweep are the same watch with different destinations. Asking synchronously
        // whether this request raised a dialog does not work - it lands after the request
        // returns, which is why the watch is delayed at all - and a synchronous keep check
        // therefore protected nothing: References opened with keep=1 and was swept anyway
        // (2026-08-06).
        RememberRaisedDialogs(standingBefore, keep: request.Query.ContainsKey("keep"));

        if (crossing.Answered && answer is not null)
        {
            return ApiServer.ApiReply.Json(answer);
        }

        // Never queued: answer at once and say the true thing. The old path waited the whole
        // budget and then blamed VBA for work that had gone nowhere.
        if (!crossing.Queued)
        {
            Log.Info($"marshal: '{request.Route}' was not queued - the surface has no overlay");
            return ApiError(
                "the editor surface has no window to run work on, so nothing was run - "
                    + "the session is shutting down or the surface is being rebuilt"
            );
        }

        /*
         * THE TIMEOUT SAYS WHERE THE TIME WENT, because "the host thread did not answer" is the
         * least useful true statement this door makes, and #12 is the proof: a four-minute
         * freeze where the busy message blamed VBA, the marshal queue was measurably idle
         * (depth 0, both ages climbing in lockstep), and nothing recorded what the request
         * itself had done. One line at the one moment it matters, so a post-mortem reads the
         * answer instead of inferring it:
         *
         *   snapshot     how long the pre-crossing dialog read took - a cross-process window
         *                read blocking is a hold BEFORE the queue, invisible to every other eye
         *   enqueued     whether this request's own action reached the queue at all
         *   depth/ages   the queue as it stands now
         *   heartbeat    what the busy message is about to blame
         */
        var queueAfter = host.MarshalQueueState();
        var crossingMs = Environment.TickCount64 - crossingBegan;
        var enqueued = queueAfter.LastEnqueueAgeMs >= 0 && queueAfter.LastEnqueueAgeMs <= crossingMs;
        Log.Info(
            $"marshal: '{request.Route}' timed out - snapshot {snapshotMs}ms, "
                + $"enqueued {(enqueued ? "yes" : "NO")}, depth {queueAfter.Depth}, "
                + $"drain age {queueAfter.LastDrainAgeMs}ms, enqueue age {queueAfter.LastEnqueueAgeMs}ms, "
                + $"heartbeat {PerfCounters.HeartbeatAgeMs}ms"
        );

        // A request that asked to keep what it opens is not rescued from it: opening a modal
        // was the point, and the caller dismisses it when finished. The lane's holder rides
        // along so the refusal can name our own long-running route instead of blaming VBA.
        var holderNow = _laneHolder;
        return AnswerBlockedRequest(
            standingBefore,
            crossing.Done,
            () => answer,
            request.Query.ContainsKey("keep"),
            holderNow,
            holderNow is null ? 0 : Environment.TickCount64 - System.Threading.Interlocked.Read(ref _laneHeldSince)
        );
    }

    /// <summary>
    /// Dialogs this door is answerable for: they were absent when a request began and present
    /// in the moments after it, so that request raised them.
    ///
    /// Attribution took three tries and the failures are the design. A snapshot taken as the
    /// request ends catches nothing, because a dialog arrives microseconds after the command
    /// returns - Run answers "ran" and the Macros dialog comes next. Comparing against
    /// "whatever was standing when the door last looked" then swept a dialog the DEVELOPER
    /// had opened between requests, which is the one outcome worth avoiding entirely
    /// (measured 2026-08-06: an Add Watch opened by hand was cancelled underneath). What
    /// works is watching for a short while AFTER each request, on a pool thread, and owning
    /// only what appears in that window.
    /// </summary>
    private readonly HashSet<string> _dialogsWeRaised = [with(StringComparer.Ordinal)];
    private readonly Lock _dialogGate = new();

    /// <summary>How long after a request a dialog may appear and still be counted as its doing.</summary>
    private static readonly int[] DialogWatchDelaysMs = [250, 750, 1750];

    /// <summary>
    /// Answers any dialog that appeared while this door was working, with a SAFE button:
    /// Cancel, then Close, then No. Never OK, Yes, Save, Delete, or Run - a dialog nobody
    /// read must not be agreed with, and every safe button means "as you were".
    ///
    /// Two conditions, both required. The dialog must have appeared since the door last
    /// looked, and the host thread must have stopped ticking for three seconds - a poll that
    /// is still running means nothing is wedged and nothing needs rescuing. A dialog the
    /// developer opened while the door was idle is in the snapshot already and is left alone,
    /// however long it stands.
    /// </summary>
}
