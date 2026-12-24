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
    private ApiServer.ApiReply? TryAnswerUiRoute(ApiServer.ApiRequest request)
    {
        switch (request.Route)
        {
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
        }

        return null;
    }
}
