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
    private string AnswerDebugRequestOnHost(
        ApiServer.ApiRequest request,
        (string? Error, bool Asked)? preProbedPageError = null
    )
    {
        request.Query.TryGetValue("by", out var by);
        return AttributedTo(by, () => AnswerDebugRouteOnHost(request, preProbedPageError));
    }

    private unsafe string AnswerDebugRouteOnHost(
        ApiServer.ApiRequest request,
        (string? Error, bool Asked)? preProbedPageError = null
    )
    {
        switch (request.Route)
        {
            case "state":
                {
                    Rect frameRect = default;
                    Rect documentsRect = default;

                    if (_frame != 0)
                    {
                        Win32.GetWindowRect(_frame, &frameRect);
                    }

                    if (_documentArea != 0)
                    {
                        Win32.GetWindowRect(_documentArea, &documentsRect);
                    }
#if DEBUG
                    const string buildConfiguration = "debug";
#else
                    const string buildConfiguration = "release";
#endif
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugStateReply(
                            Configuration: buildConfiguration,
                            ShownModule: _editorSurface?.Module,
                            ShownProject: DisplayFromProjectId(_shownProject),
                            DebugMode: _lastPublishedMode,
                            HasUnwrittenEdits: _editorSurface?.HasUnwrittenEdits ?? false,
                            // Whether the engine is ANSWERING, not whether this session got as far as
                            // constructing the service that talks to it. The old reading was true from
                            // start-up to shutdown whatever the engine did, so killing the engine
                            // process left the door reporting engineUp: true while the editor drew
                            // squiggles from the last pass that ran (found 2026-08-08 by killing it).
                            EngineUp: _analysis?.IsReady == true,
                            Frame: $"0x{_frame:X}",
                            FrameCaption: HostChrome.CaptionOf(_frame),
                            FrameVisible: _frame != 0 && Win32.IsWindowVisible(_frame),
                            FrameRect: $"{frameRect.Left},{frameRect.Top},{frameRect.Right},{frameRect.Bottom}",
                            DocumentArea: $"0x{_documentArea:X}",
                            DocumentAreaRect: $"{documentsRect.Left},{documentsRect.Top},{documentsRect.Right},{documentsRect.Bottom}",
                            PaletteOpen: _browserPalette is not null,
                            PaletteVisible: _browserPalette is { } palette && Win32.IsWindowVisible(palette.Handle),
                            SurfaceReady: _surfaceShown,
                            DevToolsPort: WebView.WebView2Surface.DevToolsPort,
                            CaretLine: _editorSurface?.CaretLine ?? 0,
                            ProcedureAtCaret: ProcedureAtPageCaret(),
                            PaletteIcon: _browserPalette?.HasIcon ?? false,
                            NativeVbeMode: _nativeVbeMode,
                            NativeImmediateOpen: SyncNativeImmediateState()
                        ),
                        DebugJsonContext.Default.DebugStateReply
                    );
                }

            case "doctor":
                {
                    // The questions that are asked at the START of every confusing session, and
                    // that cost the most when nobody thinks to ask them. Chief among them: is
                    // the code running the code I just built? A shim and a page built minutes
                    // apart, or a session serving a bundle from somewhere else entirely, produce
                    // symptoms that look like anything except what they are - three rounds of
                    // "why is my fix not in the log" on 2026-08-06 were exactly this.
                    var shimPath = Interop.ShimModule.Directory;
                    var shimFile = shimPath is null ? null : Path.Combine(shimPath, "Xlide.Vbe.Shim.dll");
                    var bundle = Interop.ShimModule.SharedDirectory is { } sharedPath
                        ? Path.Combine(sharedPath, "ui", "editor", "dist", "editor.js")
                        : null;

                    var findings = new List<string>();

                    if (shimFile is not null && File.Exists(shimFile) && bundle is not null && File.Exists(bundle))
                    {
                        var shimBuilt = File.GetLastWriteTimeUtc(shimFile);
                        var bundleBuilt = File.GetLastWriteTimeUtc(bundle);

                        /*
                         * ONE DIRECTION ONLY, and the direction is the whole point.
                         *
                         * A SHIM newer than the bundle beside it is the real hazard: something
                         * published the shim and did not redeploy the page, so the session is serving
                         * an old surface over new host code.
                         *
                         * A BUNDLE newer than the shim is the ordinary page loop - `tools\page.ps1` a
                         * dozen times in an afternoon over a shim nobody has touched - and the shim is
                         * not stale, it is finished. Measuring the gap with Duration() flagged that as
                         * suspicious too, and being refused for it costs more than the check saves:
                         * every generator opens by making a blank workbook and only then asks the
                         * doctor, so a refusal here leaves FormFixture.xlsm a blank book with no
                         * project in it. That happened twice on 2026-08-17 and cost a rebuild each
                         * time. Whether the shim matches its own SOURCES is a different question, and
                         * tools\dev.ps1 already answers it by comparing the newest .cs against the
                         * published DLL and refusing to go on.
                         */
                        var pageBehind = shimBuilt - bundleBuilt;

                        if (pageBehind > TimeSpan.FromMinutes(30))
                        {
                            findings.Add(
                                $"the shim is {pageBehind.TotalMinutes:N0} minutes newer than "
                                    + "the page bundle beside it; the page was probably not redeployed"
                            );
                        }
                    }

                    else
                    {
                        findings.Add("the shim directory does not hold both a shim and a page bundle");
                    }

                    if (_editorSurface?.PageBuildStamp is null)
                    {
                        /*
                         * A CAUSE, not the symptom restated.
                         *
                         * This used to say only that the page had not reported a stamp, which is the
                         * observation written out longhand: it names what did not happen and nothing
                         * about why. The page's own black box knows why - boot.js installs before the
                         * bundle and catches a module that throws on load - and the JavaScript context
                         * survives that throw, so it can be read out of a page that never booted.
                         *
                         * Read here rather than left to a second call, because the whole point of a
                         * doctor is that one question is enough (2026-08-09: the page died, doctor
                         * described the silence, and the reason was found by reading source).
                         */
                        // PUSHED FIRST, asked second. boot.js posts the error to the host the moment
                        // it happens, so the usual case costs nothing and works even when the surface
                        // is too far gone to answer a script. The script read stays as the fallback
                        // for a page serving an older bundle that does not push.
                        var pushed = _editorSurface?.FirstPageError;
                        var (died, asked) = pushed is not null
                            ? (pushed, true)
                            : (preProbedPageError ?? AskPageForItsError());
                        findings.Add(
                            died is not null
                                ? $"the page never reported a build stamp because it THREW while loading: {died}"
                                : asked
                                    ? "the page never reported a build stamp, and it recorded no error, so it "
                                        + "is more likely still starting than broken"
                                    : "the page never reported a build stamp, and it did not answer when asked "
                                        + "what went wrong, so the surface itself is not responding"
                        );
                    }

                    // A standing dialog owns the host thread, and every OTHER route answers normally
                    // while it does - so a session can look healthy for minutes while nothing it is
                    // asked to do can run. It was found by a person looking at the screen, which is
                    // the one instrument a harness does not have (2026-08-07).
                    foreach (var standing in DialogWatch.Dialogs())
                    {
                        var says = standing.Text.Length > 0 ? $": {standing.Text}" : string.Empty;
                        findings.Add(
                            $"a dialog is standing and owns the host thread{says} "
                                + $"(buttons: {string.Join(", ", standing.Buttons)})"
                        );
                    }

                    if (_analysis is null)
                    {
                        findings.Add("the analysis engine is not up, so diagnostics will stay empty");
                    }

                    else if (!_analysis.IsReady)
                    {
                        // Distinct from the case above, and the more dangerous one: the service is
                        // there, the last pass's findings are still drawn, and nothing new will ever
                        // be analysed unless the engine comes back. The doctor called that healthy
                        // until 2026-08-08. Since #257 the service starts a dead engine again a few
                        // times, so this is either the moment in between or the restarts being spent.
                        findings.Add(
                            "the analysis engine is not answering, so the findings on screen "
                                + "are from the last pass that ran (it is started again at the next pass, up to three times)"
                        );
                    }

                    if (_ghostReaders is null)
                    {
                        findings.Add("the ghost readers are not attached, so Locals and Watch cannot fill");
                    }

                    // Only diagnostic while something should be ticking. An idle editor stops
                    // polling by design, and a doctor that called that a fault would cry wolf on
                    // every quiet session - which it did, the first time it ran (2026-08-06).
                    if (PerfCounters.PollingExpected && PerfCounters.HeartbeatAgeMs > 5000)
                    {
                        findings.Add(
                            $"the host thread has not ticked for {PerfCounters.HeartbeatAgeMs}ms "
                                + "while it should be polling; something is holding it (check the dialogs route)"
                        );
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugDoctorReply(
                            Healthy: findings.Count == 0,
                            ShimPath: shimFile ?? "(unknown)",
                            ShimBuiltUtc: shimFile is not null && File.Exists(shimFile)
                                ? File
                                    .GetLastWriteTimeUtc(shimFile)
                                    .ToString("O")
                                : "(missing)",
                            BundleBuiltUtc: bundle is not null && File.Exists(bundle)
                                ? File
                                    .GetLastWriteTimeUtc(bundle)
                                    .ToString("O")
                                : "(missing)",
                            PageBuildStamp: _editorSurface?.PageBuildStamp ?? "(none reported)",
                            // Whether the engine is ANSWERING, not whether this session got as far as
                            // constructing the service that talks to it. The old reading was true from
                            // start-up to shutdown whatever the engine did, so killing the engine
                            // process left the door reporting engineUp: true while the editor drew
                            // squiggles from the last pass that ran (found 2026-08-08 by killing it).
                            EngineUp: _analysis?.IsReady == true,
                            GhostReadersUp: _ghostReaders is not null,
                            SurfaceReady: _surfaceShown,
                            Findings: [.. findings],
                            NativeLayout: _nativeLayout
                        ),
                        DebugJsonContext.Default.DebugDoctorReply
                    );
                }

            case "native":
                {
                    // THE HOST'S OWN EDITOR, underneath the surface that covers it.
                    //
                    // Everything else this door reports is the page, or the workbook. Neither is
                    // what Run, Step, Compile and ToggleBreakpoint act on: those act on the native
                    // ACTIVE CODE PANE and the caret inside it. A page showing one module while the
                    // editor's active pane is another is a Run that executes elsewhere and a
                    // breakpoint set on the wrong line, with nothing on screen to say so.
                    //
                    // Asked for by the developer 2026-08-08 -- "are you validating the vbe native
                    // editor surface is staying in sync" -- and the honest answer was no: every
                    // check until then read the page and the workbook and never the panes below.
                    using var activePane = _editor.GetObject("ActiveCodePane");

                    string? activeModule = null;
                    string? activeProject = null;
                    var caretLine = 0;
                    var caretColumn = 0;
                    var nativeLines = 0;
                    string? nativeText = null;

                    if (activePane is not null)
                    {
                        Span<int> selection = stackalloc int[4];

                        try
                        {
                            activePane.InvokeInt32s("GetSelection", selection);
                            caretLine = selection[0];
                            caretColumn = selection[1];
                        }

                        catch (Exception)
                        {
                            // A pane mid-teardown answers nothing; the rest of the picture stands.
                        }

                        using var codeModule = activePane.GetObject("CodeModule");
                        using var component = codeModule?.GetObject("Parent");
                        activeModule = component?.GetString("Name");

                        // THE PANE'S TEXT, not a proxy for it. Names agreeing is not parity and
                        // neither is a line count: what a developer means by "the editor is in sync"
                        // is that the code is the same code. A surface holding an empty document for
                        // a module the host has 42 lines of passed every name comparison there was,
                        // and showed a blank editor (2026-08-08).
                        //
                        // Hashed rather than shipped, because this is asked after every step of a
                        // randomised walk; `text=1` carries the actual text for the run that fails.
                        nativeLines = codeModule?.GetInt32("CountOfLines") ?? 0;
                        nativeText = component is null ? null : ProjectReader.ReadSource(component);

                        using var collection = component?.GetObject("Collection");
                        using var owner = collection?.GetObject("Parent");
                        activeProject = owner is null ? null : DisplayFromProjectId(ProjectReader.Identity(owner).Id);
                    }

                    var surfaceText = _editorSurface?.Text;
                    var wantText = Flag(request, "text");

                    // EVERY open pane, each with the host's content and the surface's side by side.
                    //
                    // The active one is not the only one that can drift. A background tab holds a
                    // copy the developer is not looking at, so a module written from outside while
                    // its tab sits behind another goes stale with nothing to notice until it is
                    // clicked - and then it is the developer who notices.
                    var paneRows = (ReadOpenModules() ?? [])
                        .Select(
                            pane =>
                            {
                                string? hostText = null;

                                try
                                {
                                    using var found = FindComponent(
                                        pane.Name,
                                        ProjectIdFromDisplay(pane.Project),
                                        out _
                                    );
                                    hostText = found is null ? null : ProjectReader.ReadSource(found);
                                }

                                catch (Exception)
                                {
                                    // A component mid-teardown answers nothing; it is reported as unknown
                                    // rather than as a disagreement.
                                }

                                return new DebugNativePaneRow(
                                    pane.Name,
                                    pane.Project,
                                    ContentKey(hostText),
                                    ContentKey(_editorSurface?.TextOf(pane.Name, pane.Project))
                                );
                            }
                        )
                        .ToArray();

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugNativeReply(
                            activeModule,
                            activeProject,
                            caretLine,
                            caretColumn,
                            paneRows,
                            _editorSurface?.Module,
                            DisplayFromProjectId(_shownProject),
                            nativeLines,
                            surfaceText?.Split('\n').Length ?? 0,
                            ContentKey(nativeText),
                            ContentKey(surfaceText),
                            wantText ? nativeText : null,
                            wantText ? surfaceText : null
                        ),
                        DebugJsonContext.Default.DebugNativeReply
                    );
                }

            case "windows":
                {
                    var rows = new List<DebugWindowRow>();
                    using var windows = _editor.GetObject("Windows");
                    var count = windows?.GetInt32("Count") ?? 0;

                    for (var i = 1; i <= count; i++)
                    {
                        using var window = windows!.GetItem(i);

                        if (window is not null)
                        {
                            rows.Add(
                                new DebugWindowRow(
                                    window.GetInt32("Type"),
                                    window.GetString("Caption") ?? string.Empty,
                                    window.GetBool("Visible"),
                                    window.GetInt32("HWnd")
                                )
                            );
                        }
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugWindowsReply([.. rows]),
                        DebugJsonContext.Default.DebugWindowsReply
                    );
                }

            case "menus":
                {
                    /*
                     * THE EDITOR'S MENUS, WITH THEIR IDS, including the ones the surface suppresses.
                     *
                     * The suppression table in VbeMenus is a list of numbers, and until this existed
                     * the only way to learn a number was to enumerate the bar by hand once and write
                     * it into a comment. That is how a table of magic numbers goes quietly out of
                     * date, and it is why removing a menu was a measurement session rather than an
                     * edit. `suppressed` is this session's own answer about each one, so what the
                     * table does can be read back rather than inferred.
                     *
                     * `path` is the position chain, comma separated; absent means the bar itself.
                     */
                    request.Query.TryGetValue("path", out var menuPath);
                    var positions = (menuPath ?? string.Empty)
                        .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                        .Select(part => int.TryParse(part, out var one) ? one : 0)
                        .Where(one => one > 0)
                        .ToArray();

                    var menuRows = VbeMenus
                        .Describe(_editor, positions)
                        .Select(
                            row => new DebugMenuRow(
                                row.Index,
                                row.Id,
                                row.Caption,
                                row.Popup,
                                row.Enabled,
                                row.Suppressed
                            )
                        )
                        .ToArray();

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugMenusReply(string.Join(",", positions), menuRows),
                        DebugJsonContext.Default.DebugMenusReply
                    );
                }

            case "bars" when request.Query.TryGetValue("name", out var barsName) && barsName.Length > 0:
                {
                    /*
                     * WHERE A COMMAND LIVES, AND WHICH COPY ANSWERS.
                     *
                     * `command` reports one word - "currently disabled" - and until this existed there
                     * was no way to ask which of the several controls carrying that command said it.
                     * Reset alone is on the menu bar, on two toolbars and on three context menus, and
                     * this surface hides every toolbar the editor came with, so a greyed answer could
                     * be a copy nobody can see. Issue #9 is a break with every debug command refused
                     * and no visible cause; a reading that cannot name the copy cannot tell a real
                     * refusal from a stale one.
                     *
                     * `mode` beside it is the ACTIVE PROJECT's, read live rather than from the polled
                     * value the page is told, because a stale published mode looks exactly the same
                     * from the outside.
                     */
                    var barsId = VbeCommands.ForName(barsName);

                    if (barsId == 0 && !int.TryParse(barsName, out barsId))
                    {
                        return HostError(
                            $"unknown command name {barsName}; pass a name "
                                + "VbeCommands.ForName knows, or a bare identifier"
                        );
                    }

                    var places = VbeCommands
                        .Places(_editor, barsId)
                        .Select(place => new DebugBarRow(place.Bar, place.BarVisible, place.Enabled, place.State))
                        .ToArray();

                    string? activeProject = null;
                    var liveMode = -1;
                    string? modeError = null;

                    try
                    {
                        using var active = _editor.GetObject("ActiveVBProject");
                        activeProject = active?.GetString("Name");
                        liveMode = active?.GetInt32("Mode") ?? -1;
                    }

                    catch (Exception ex)
                    {
                        // NAMED, NEVER SWALLOWED. The debug-state poll swallows this same failure and
                        // leaves the page holding whatever mode it last heard, which is one of the
                        // ways a session can report break long after the break is over.
                        modeError = $"{ex.GetType().Name}: {ex.Message}";
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugBarsReply(
                            barsName,
                            barsId,
                            places,
                            places.Count(row => row.Enabled),
                            activeProject,
                            liveMode,
                            _lastPublishedMode,
                            modeError
                        ),
                        DebugJsonContext.Default.DebugBarsReply
                    );
                }

            /*
             * THE ATTRIBUTE ANNOTATIONS OF ONE MODULE, and the drift between them and what the
             * saved module carries - read through the object model now, so a caller need not wait
             * for a pass. POST action=apply writes the annotations into the attributes through the
             * export-rewrite-import the menu and the quick fix use; action=remove takes one
             * attribute away (kind=<annotation> target=<member>? occurrence=<n>?). Both refuse in
             * the debugger and on a document module, in words.
             */
            case "attributes" when request.Query.TryGetValue("module", out var attributesModule)
                && attributesModule.Length > 0:
                {
                    request.Query.TryGetValue("project", out var attributesProject);

                    if (
                        ResolveNamedProject(attributesProject, out var attributesUnknown) is null
                            && attributesUnknown is not null
                    )
                    {
                        return HostError(attributesUnknown);
                    }

                    if (request.Query.TryGetValue("action", out var attributesAction))
                    {
                        switch (attributesAction)
                        {
                            case "apply":
                                {
                                    var refused = ApplyAttributes(
                                        attributesModule,
                                        attributesProject,
                                        out var changes,
                                        out var skipped
                                    );
                                    return refused is not null
                                        ? HostError(refused)
                                        : System.Text.Json.JsonSerializer.Serialize(
                                            new DebugAttributesAppliedReply(
                                                true,
                                                attributesModule,
                                                [.. changes.Select(one => one.ToString())],
                                                [.. skipped]
                                            ),
                                            DebugJsonContext.Default.DebugAttributesAppliedReply
                                        );
                                }

                            case "remove":
                                {
                                    request.Query.TryGetValue("kind", out var kindText);

                                    if (
                                        !Enum.TryParse<Xlide.Vbe.Core.Vba.AnnotationKind>(
                                            kindText,
                                            ignoreCase: true,
                                            out var kind
                                        )
                                    )
                                    {
                                        return HostError(
                                            $"'{kindText}' is not an attribute annotation; pass kind=one of "
                                                + string.Join(", ", Enum.GetNames<Xlide.Vbe.Core.Vba.AnnotationKind>())
                                        );
                                    }

                                    request.Query.TryGetValue("target", out var target);
                                    var occurrence = request.Query.TryGetValue("occurrence", out var occurrenceText)
                                        && int.TryParse(occurrenceText, out var parsedOccurrence)
                                        ? parsedOccurrence
                                        : 0;
                                    var refused = RemoveAttribute(
                                        attributesModule,
                                        attributesProject,
                                        kind,
                                        string.IsNullOrEmpty(target) ? null : target,
                                        occurrence,
                                        out var changes
                                    );
                                    return refused is not null
                                        ? HostError(refused)
                                        : System.Text.Json.JsonSerializer.Serialize(
                                            new DebugAttributesAppliedReply(
                                                true,
                                                attributesModule,
                                                [.. changes.Select(one => one.ToString())],
                                                []
                                            ),
                                            DebugJsonContext.Default.DebugAttributesAppliedReply
                                        );
                                }

                            default:
                                return HostError(
                                    $"'{attributesAction}' is not an attributes action; pass action=apply or action=remove"
                                );
                        }
                    }

                    var described = DescribeAttributes(attributesModule, attributesProject, out var describeRefused);
                    return described is null
                        ? HostError(describeRefused ?? $"'{attributesModule}' could not be described")
                        : System.Text.Json.JsonSerializer.Serialize(
                            described,
                            DebugJsonContext.Default.DebugAttributesReply
                        );
                }

            case "sync":
                return HandleSyncSettings(request.Query);

            // The VBA test runner, mirrored: the same brain the Tests pane presses. No action
            // answers the snapshot alone; `run` waits for the whole run (the pane streams the
            // same results live), `debug` waits for the debug session to end, which is the
            // honest shape of debugging - the fleet's other doors still answer meanwhile.
            case "tests":
                {
                    request.Query.TryGetValue("action", out var testsAction);
                    request.Query.TryGetValue("module", out var testsModule);
                    request.Query.TryGetValue("test", out var testsTarget);
                    request.Query.TryGetValue("file", out var testsFile);
                    request.Query.TryGetValue("tags", out var testsTags);
                    request.Query.TryGetValue("outcomes", out var testsOutcomes);

                    var testsDetail = "listed";

                    if (testsAction is { Length: > 0 } and not "list")
                    {
                        // `run` says what it means by what it carries: a test, a module, a file, or
                        // nothing at all - which is every test in every open file.
                        var testsVerb = testsAction == "run" && testsTarget is { Length: > 0 }
                            ? "runOne"
                            : testsAction == "run" && testsModule is { Length: > 0 }
                                ? "runModule"
                                : testsAction == "run" && testsFile is { Length: > 0 } ? "runFile" : testsAction;
                        testsDetail = HandleTestsAction(
                            testsVerb,
                            testsTarget is { Length: > 0 } ? testsTarget : testsModule,
                            testsFile,
                            testsTags,
                            testsOutcomes
                        );
                    }

                    // From the CACHE, not a fresh walk: every action above has just walked the open
                    // files itself, so a second read here answers the same thing at the same cost
                    // again - a third of a second on a large project, on every route call
                    // (measured 2026-08-20). A bare list with nothing walked yet still reads.
                    var testsNow = TestsSnapshotCached();
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugTestsReply(
                            testsDetail,
                            testsNow.Support,
                            testsNow.Running,
                            testsNow.CurrentTest,
                            testsNow.RanAt,
                            testsNow.Files,
                            testsNow.Rows
                        ),
                        DebugJsonContext.Default.DebugTestsReply
                    );
                }

            /*
             * THE CHANGE LOG: what happened to this project's module code, by whom, in rounds.
             *
             * Supports listing rounds (`action=list`), reading round text or diffs (`action=text`,
             * `action=diff`, `action=diff&since=accept`), closing and naming a round boundary
             * (`action=snapshot&label=`), marking reviewed work (`action=accept`), and restoring
             * or rejecting to a recorded boundary (`action=restore&round=N`, `action=reject`),
             * where every restore is itself recorded as a new attributable round.
             */
            case "changes":
                return ExecuteChangesAction(request.Query, fromApi: true);

            // What a control of a KIND holds untouched, measured from a bare instance of the
            // coclass MSForms registers - no form, no workbook, nothing on screen. This is the
            // inventory the markup projection compares against to decide what a developer has
            // actually changed, and reading it is how anyone checks that claim.
            case "defaults" when request.Query.TryGetValue("type", out var defaultsType) && defaultsType.Length > 0:
                {
                    var known = _controlDefaults.For(defaultsType);
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugDefaultsReply(
                            defaultsType,
                            known.Count,
                            [
                                .. known
                                    .OrderBy(one => one.Key, StringComparer.OrdinalIgnoreCase)
                                    .Select(one => new DebugDefaultRow(one.Key, one.Value))
                            ]
                        ),
                        DebugJsonContext.Default.DebugDefaultsReply
                    );
                }

            // The markup language's whole vocabulary, exactly as the designer tab's completions
            // and hovers hold it: one answer, two doors. `module` names a live form so the Form's
            // own entry can be described; without it every other kind still answers.
            case "vocabulary":
                {
                    request.Query.TryGetValue("module", out var vocabularyModule);
                    request.Query.TryGetValue("project", out var vocabularyProject);

                    string? vocabularyProjectId = null;

                    if (vocabularyModule is { Length: > 0 })
                    {
                        vocabularyProjectId = ResolveNamedProject(vocabularyProject, out var vocabularyUnknown);

                        if (vocabularyUnknown is not null)
                        {
                            return HostError(vocabularyUnknown);
                        }
                    }

                    using var vocabularyForm = vocabularyModule is { Length: > 0 }
                        ? FindComponent(vocabularyModule, vocabularyProjectId, out _)
                        : null;
                    return System.Text.Json.JsonSerializer.Serialize(
                        new FormMarkupVocabularyMessage(
                            "formMarkupVocabulary",
                            FormMarkupVocabulary.Of(_controlDefaults, _propertyTypes, vocabularyForm)
                        ),
                        EditorMessageContext.Default.FormMarkupVocabularyMessage
                    );
                }

            case "designer" when request.Query.TryGetValue("module", out var designerModule)
                && designerModule.Length > 0:
                {
                    // A UserForm's design, read and mutated through the MSForms designer object
                    // model - docs/userform-designer.md's M1 instrument. No action reads; add,
                    // remove and set are the three mutations a form fixture is made of, and they
                    // go through the same model the native toolbox calls, which is what keeps a
                    // form built here byte-compatible with one built by hand.
                    request.Query.TryGetValue("project", out var designerProject);

                    if (!request.Query.TryGetValue("action", out var designerAction) || designerAction.Length == 0)
                    {
                        // format=markup answers the same walk projected through Core's printer:
                        // the form as text, in the markup layer's dialect.
                        return request.Query.TryGetValue("format", out var designerFormat)
                            && string.Equals(designerFormat, "markup", StringComparison.OrdinalIgnoreCase)
                            ? DesignerMarkup(designerModule, designerProject)
                            : DesignerRead(designerModule, designerProject);
                    }

                    switch (designerAction)
                    {
                        case "applyMarkup":
                            return request.Body.Length > 0
                                ? DesignerApplyMarkup(designerModule, designerProject, request.Body)
                                : HostError("applyMarkup takes the markup document as the request body");

                        case "add":
                            {
                                request.Query.TryGetValue("type", out var addType);

                                if (addType is not { Length: > 0 })
                                {
                                    return HostError("add needs type=<control kind or ProgID>");
                                }

                                request.Query.TryGetValue("name", out var addName);
                                request.Query.TryGetValue("parent", out var addParent);
                                request.Query.TryGetValue("left", out var addLeft);
                                request.Query.TryGetValue("top", out var addTop);
                                request.Query.TryGetValue("width", out var addWidth);
                                request.Query.TryGetValue("height", out var addHeight);
                                return DesignerAdd(
                                    designerModule,
                                    designerProject,
                                    addType,
                                    addName,
                                    addParent,
                                    DesignerNumber(addLeft),
                                    DesignerNumber(addTop),
                                    DesignerNumber(addWidth),
                                    DesignerNumber(addHeight)
                                );
                            }

                        case "remove":
                            return request.Query.TryGetValue("name", out var removeName) && removeName.Length > 0
                                ? DesignerRemove(designerModule, designerProject, removeName)
                                : HostError("remove needs name=<control>");

                        case "set":
                            {
                                request.Query.TryGetValue("name", out var setName);
                                request.Query.TryGetValue("property", out var setProperty);
                                request.Query.TryGetValue("value", out var setValue);
                                request.Query.TryGetValue("as", out var setAs);
                                return setProperty is { Length: > 0 } && setValue is not null
                                    ? DesignerSet(
                                        designerModule,
                                        designerProject,
                                        setName,
                                        setProperty,
                                        setValue,
                                        setAs
                                    )
                                    : HostError(
                                        "set needs property= and value=; name= targets a control, omitted targets the form"
                                    );
                            }

                        case "zorder":
                            {
                                request.Query.TryGetValue("name", out var zName);
                                request.Query.TryGetValue("to", out var zTo);
                                return zName is { Length: > 0 }
                                    ? DesignerZOrder(
                                        designerModule,
                                        designerProject,
                                        zName,
                                        !string.Equals(zTo, "back", StringComparison.OrdinalIgnoreCase)
                                    )
                                    : HostError("zorder needs name=<control> and to=front|back");
                            }

                        case "autosize":
                            {
                                request.Query.TryGetValue("name", out var fitName);
                                return designerModule is { Length: > 0 } && fitName is { Length: > 0 }
                                    ? DesignerAutoSize(designerModule, designerProject, fitName)
                                    : HostError("autosize needs module=<form> and name=<control>");
                            }

                        case "liveness":
                            return DesignerLiveness();

                        case "baseline":
                            return designerModule is { Length: > 0 }
                                ? DesignerBaseline(designerModule, designerProject)
                                : HostError("baseline needs module=<form>");

                        default:
                            return HostError(
                                $"designer action '{designerAction}' is not add, remove, set, zorder, "
                                    + "liveness or baseline"
                            );
                    }
                }

            case "component" when request.Query.TryGetValue("action", out var componentAction):
                {
                    // Adding, renaming and removing components, from INSIDE.
                    //
                    // This is what a fixture is made of, and until now it was the one thing a harness
                    // had to reach in through `Workbook.VBProject` for - which needs "Trust access to
                    // the VBA project object model" turned on. The add-in is already past that gate:
                    // the host hands it the VBE at OnConnection. So the fixture can be built through
                    // the door, and the setting can stay off (2026-08-07).
                    request.Query.TryGetValue("name", out var componentName);
                    request.Query.TryGetValue("project", out var componentProject);
                    var componentOwner = ResolveNamedProject(componentProject, out var componentUnknown)
                        ?? _shownProject;

                    if (componentUnknown is not null)
                    {
                        return HostError(componentUnknown);
                    }

                    // A STOPPED PROJECT WILL NOT TAKE COMPONENTS EITHER, and says so only as a bare
                    // COM error naming nothing - the same shape as the write path's, and refused for
                    // the same reason (issue #6). Adding or removing a module in break mode means
                    // resetting the developer's run, which is theirs to decide.
                    if (ProjectModeNow() != DesignMode)
                    {
                        return HostError(
                            $"the project is stopped in the debugger, so '{componentName}' "
                                + "was not touched. Changing components now would reset it and lose the run. "
                                + "Press Reset in the editor, or POST command?name=reset, and ask again."
                        );
                    }

                    try
                    {
                        switch (componentAction)
                        {
                            case "add":
                                {
                                    request.Query.TryGetValue("kind", out var kindText);
                                    return AddComponent(kindText, componentName, componentProject, componentOwner);
                                }

                            case "remove":
                                {
                                    if (componentName is not { Length: > 0 })
                                    {
                                        return HostError("remove needs a name");
                                    }

                                    // THE PRODUCT'S OWN REMOVAL, not a second one written here.
                                    //
                                    // This used to be its own COM call: find the component, call Remove,
                                    // republish. That was true of the collection and false of everything
                                    // else - the page's unwritten edits were left to be flushed into a
                                    // module that no longer existed, and this session went on holding a
                                    // baseline and breakpoints for it. A harness removing a component saw
                                    // a different machine state than a developer removing the same one
                                    // from the tree, which is exactly what the api is not allowed to do.
                                    var refused = RemoveComponent(componentName, componentProject);

                                    if (refused is not null)
                                    {
                                        return HostError(refused);
                                    }

                                    return System.Text.Json.JsonSerializer.Serialize(
                                        new DebugComponentReply(true, componentName, "remove"),
                                        DebugJsonContext.Default.DebugComponentReply
                                    );
                                }

                            case "rename":
                                {
                                    // The COMPONENT only. Renaming a module AND everything that names it
                                    // is `renameModule` through the page, which is a different operation
                                    // with an engine behind it; this is the fixture-building primitive.
                                    if (
                                        componentName is not { Length: > 0 }
                                        || !request.Query.TryGetValue("newName", out var newName)
                                        || newName.Length == 0
                                    )
                                    {
                                        return HostError("rename needs name and newName");
                                    }

                                    using var target = FindComponent(componentName, componentOwner, out _);

                                    if (target is null)
                                    {
                                        return HostError($"'{componentName}' is not a component of this project");
                                    }

                                    _editorSurface?.FlushEdits();
                                    target.SetString("Name", newName);
                                    var readBack = target.GetString("Name") ?? newName;
                                    Log.Info($"component: renamed {componentName} to {readBack}");

                                    // THE SESSION'S OWN ADOPTION, for the reason `remove` above gives.
                                    // Setting the name on the component renames it in the collection and
                                    // nowhere else: the write baseline and the breakpoint record are both
                                    // keyed by module name, so they stayed under the old one and stopped
                                    // describing anything. A breakpoint the developer can see and the
                                    // session can no longer find is the same defect the removal path was
                                    // fixed for. AdoptRename re-keys both, moves the properties target,
                                    // reloads the surface when the shown module is the one that moved,
                                    // and calls ComponentsChanged itself.
                                    AdoptRename(componentName, readBack, componentOwner);

                                    return System.Text.Json.JsonSerializer.Serialize(
                                        new DebugComponentReply(true, readBack, "rename"),
                                        DebugJsonContext.Default.DebugComponentReply
                                    );
                                }

                            case "export":
                                {
                                    if (
                                        componentName is not { Length: > 0 }
                                        || !request.Query.TryGetValue("path", out var exportPath)
                                        || exportPath.Length == 0
                                    )
                                    {
                                        return HostError("export needs name and path");
                                    }

                                    var exportRefused = ExportComponentToPath(
                                        componentName,
                                        componentOwner,
                                        exportPath,
                                        out var exportedName
                                    );

                                    if (exportRefused is not null)
                                    {
                                        return HostError(exportRefused);
                                    }

                                    return System.Text.Json.JsonSerializer.Serialize(
                                        new DebugComponentReply(true, exportedName, "export", [exportPath]),
                                        DebugJsonContext.Default.DebugComponentReply
                                    );
                                }

                            case "stageDrag":
                                {
                                    if (componentName is not { Length: > 0 })
                                    {
                                        return HostError("stageDrag needs name");
                                    }

                                    request.Query.TryGetValue("format", out var dragFormat);
                                    var dragAsText = string.Equals(
                                        dragFormat,
                                        "txt",
                                        StringComparison.OrdinalIgnoreCase
                                    );
                                    var stageRefused = StageComponentForDrag(
                                        componentName,
                                        componentOwner,
                                        dragAsText,
                                        out var stageDir,
                                        out var stagedPaths,
                                        out var stagedName
                                    );

                                    if (stageRefused is not null)
                                    {
                                        TryDeleteDirectory(stageDir);
                                        return HostError(stageRefused);
                                    }

                                    try
                                    {
                                        var dataObj = Interop.ShellFileDrag.CreateFileDataObject(stagedPaths);

                                        if (dataObj == 0)
                                        {
                                            return HostError("ShellFileDrag.CreateFileDataObject returned 0");
                                        }

                                        try
                                        {
                                            if (!Interop.ShellFileDrag.HasCfHdrop(dataObj))
                                            {
                                                return HostError("staged IDataObject does not expose CF_HDROP");
                                            }
                                        }

                                        finally
                                        {
                                            Interop.ShellFileDrag.ReleaseComPointer(dataObj);
                                        }

                                        var fileNames = stagedPaths
                                            .Select(Path.GetFileName)
                                            .Where(f => f is not null)
                                            .Cast<string>()
                                            .ToArray();
                                        return System.Text.Json.JsonSerializer.Serialize(
                                            new DebugComponentReply(true, stagedName, "stageDrag", fileNames),
                                            DebugJsonContext.Default.DebugComponentReply
                                        );
                                    }

                                    finally
                                    {
                                        TryDeleteDirectory(stageDir);
                                    }
                                }

                            default:
                                return HostError(
                                    $"unknown action {componentAction}; use add, remove, rename, export or stageDrag"
                                );
                        }
                    }

                    catch (Exception ex)
                    {
                        Log.Error($"component: {componentAction} failed", ex);
                        return HostError($"{componentAction} failed: {ex.Message.Trim()}");
                    }
                }

            case "pane" when request.Query.TryGetValue("action", out var paneAction)
                && request.Query.TryGetValue("module", out var paneModule)
                && paneModule.Length > 0:
                {
                    // Opening and CLOSING a module's pane.
                    //
                    // `caret` opens one on the way to a line, and until now nothing closed one - so
                    // every test of what the tab strip does when a tab goes had to reach into the
                    // page's private workspace through eval, which is a test of the probe as much as
                    // of the thing. Four defects in the strip this week were found that way and each
                    // one needed the reach rewritten (2026-08-07).
                    request.Query.TryGetValue("project", out var paneProject);
                    var paneOwner = ResolveNamedProject(paneProject, out var paneUnknown) ?? _shownProject;

                    if (paneUnknown is not null)
                    {
                        return HostError(paneUnknown);
                    }

                    switch (paneAction)
                    {
                        case "open":
                            // The workbook is PASSED ON. It was computed and then dropped, so
                            // `project=` did nothing at all on open and a bare name resolved
                            // shown-project-first - meaning the second workbook's copy of a shared
                            // module name could not be opened from a script by any argument.
                            //
                            // That is why the two-workbook state was unreachable from the harness, and
                            // why every defect in this class had to be found by hand. A stress walk
                            // seeded with both workbooks' Helpers silently held only one of them and
                            // passed its label checks vacuously (2026-08-07).
                            // And its answer is the show's answer: opening a module that is not there
                            // replied ok, which is the same lie the write route told about a module
                            // that is not there (2026-08-09).
                            //
                            // `face=design` opens a form's DESIGNER TAB instead - the same method
                            // the page's own activate uses, so the api leaves the state the click
                            // would (the mirror rule). Its refusals go to the surface as notices,
                            // the way the click's do; the route reads the tab's presence back from
                            // the published strip rather than being answered twice.
                            if (request.Query.TryGetValue("face", out var paneFace) && paneFace == "design")
                            {
                                OpenDesignerTab(paneModule, DisplayFromProjectId(paneOwner));
                                var openedTab = _designerTabs.Any(
                                    tab => string.Equals(tab.Module, paneModule, StringComparison.OrdinalIgnoreCase)
                                        && (paneOwner is null
                                            || string.Equals(
                                                tab.ProjectId,
                                                paneOwner,
                                                StringComparison.OrdinalIgnoreCase
                                            ))
                                );
                                return openedTab ? HostOk() : HostError($"{paneModule} has no designer tab to open");
                            }

                            var showed = ShowModule(paneModule, DisplayFromProjectId(paneOwner));
                            return showed is null ? HostOk() : HostError(showed);

                        case "close":
                            {
                                // Through the same gate the tab's own X uses, so a module with unwritten
                                // edits gets the question rather than the guillotine - and `action` is how
                                // a caller answers it in advance.
                                //
                                // And its answer is the close's answer, for the reason the `open` branch
                                // above gives: a save that would not save, a revert the module refused,
                                // and a confirm now standing on screen all left the tab where it was and
                                // all replied ok.
                                if (request.Query.TryGetValue("face", out var closeFace) && closeFace == "design")
                                {
                                    // A designer tab has no unsaved-text question on this side; the
                                    // page owns unapplied markup and asks its own.
                                    CloseDesignerTab(paneModule, DisplayFromProjectId(paneOwner));
                                    return HostOk();
                                }

                                request.Query.TryGetValue("answer", out var closeAnswer);
                                var closed = OnModuleCloseRequested(
                                    paneModule,
                                    DisplayFromProjectId(paneOwner),
                                    closeAnswer
                                );
                                return System.Text.Json.JsonSerializer.Serialize(
                                    new DebugCloseReply(closed.Closed, closed.Detail, closed.Awaiting),
                                    DebugJsonContext.Default.DebugCloseReply
                                );
                            }

                        case "closeNative":
                            {
                                // The OTHER direction: the host's own pane window closing, which is what
                                // a developer's click on the native child's close box produces - and the
                                // direction the 2026-08-04 dead-tab defect lived in, because a HIDDEN
                                // pane's close fires no Changed and the strip kept its tab. Until this
                                // existed that path could only be produced through Application.VBE from
                                // outside, which project trust gates; in here the pane list is ours.
                                //
                                // A DESIGNATED DEVIATION from `close` above, and the deviation is the
                                // subject: the native close box asks no unwritten-edits question - that
                                // question belongs to the page's tab X - so none is asked here. The tab
                                // disappears because the tracker notices the window go, not because this
                                // route told the page anything.
                                var went = CloseThroughObjectModel(paneModule, paneOwner);
                                return System.Text.Json.JsonSerializer.Serialize(
                                    new DebugCloseReply(
                                        went,
                                        went
                                            ? "the pane's window was closed through the editor's own pane list"
                                            : $"no pane of {paneModule} exists to close",
                                        null
                                    ),
                                    DebugJsonContext.Default.DebugCloseReply
                                );
                            }

                        default:
                            return HostError($"unknown action {paneAction}; use open, close or closeNative");
                    }
                }

            case "palette" when request.Query.TryGetValue("action", out var paletteAction):
                {
                    // The palette's lifecycle, drivable. Summoning it always had a door (the
                    // objectBrowser command, which means SUMMON and not toggle); putting it away had
                    // none, so every probe that opened it either left it standing in front of the
                    // next probe or reached for a window message from outside (2026-08-12). Hiding
                    // is what the palette's own close box does - its WM_CLOSE handler hides, state
                    // intact, and the next summons presents the same page.
                    if (paletteAction != "hide")
                    {
                        return HostError($"unknown action {paletteAction}; use hide (objectBrowser is the summons)");
                    }

                    if (_browserPalette is not { } paletteToHide)
                    {
                        return System.Text.Json.JsonSerializer.Serialize(
                            new DebugVisibilityReply(false, "no palette exists; nothing to hide", false),
                            DebugJsonContext.Default.DebugVisibilityReply
                        );
                    }

                    paletteToHide.Hide();
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugVisibilityReply(
                            true,
                            "hidden, state intact; the objectBrowser command presents it again",
                            Win32.IsWindowVisible(paletteToHide.Handle)
                        ),
                        DebugJsonContext.Default.DebugVisibilityReply
                    );
                }

            case "frame" when request.Query.TryGetValue("action", out var frameAction):
                {
                    // The editor window itself, drivable: the one pair of gestures every developer
                    // makes daily and no route could produce - closing the editor and bringing it
                    // back. Closing shipped a crash once (lesson 27), and until now only a probe
                    // sending window messages from OUTSIDE the process could exercise it.
                    if (_frame == 0)
                    {
                        return HostError("the session has no editor frame to act on");
                    }

                    switch (frameAction)
                    {
                        case "close":
                            // POSTED, not sent, and that is the design: SC_CLOSE delivered by the
                            // pump after this body returns is byte-for-byte the developer's X click,
                            // and the editor runs its whole close path - the hide, the palette
                            // follow, the placement retreat - outside this request. So `visible`
                            // still reads true in this reply; the outcome is observed on
                            // state.frameVisible, the rule every posted effect on this door lives by.
                            Win32.PostMessage(_frame, Win32.WmSysCommand, Win32.ScClose, 0);
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(
                                    true,
                                    "SC_CLOSE posted; observe state.frameVisible for the outcome",
                                    Win32.IsWindowVisible(_frame)
                                ),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "show":
                            {
                                // The same end state Excel's own Developer > Visual Basic button reaches:
                                // the editor's main window made visible. Synchronous, so the answer here
                                // IS the outcome.
                                using var mainWindow = _editor.GetObject("MainWindow");
                                mainWindow?.SetBool("Visible", true);
                                var showing = Win32.IsWindowVisible(_frame);
                                return System.Text.Json.JsonSerializer.Serialize(
                                    new DebugVisibilityReply(
                                        showing,
                                        showing
                                            ? "the editor window is on screen"
                                            : "MainWindow was told to show and the frame still reads hidden",
                                        showing
                                    ),
                                    DebugJsonContext.Default.DebugVisibilityReply
                                );
                            }

                        case "native":
                            EnterNativeVbeMode();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(true, "switched to native VBE", _nativeVbeMode),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "xlide":
                            ExitNativeVbeMode();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(true, "returned to XLIDE", !_nativeVbeMode),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "toggleNative":
                            ToggleNativeVbeMode();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(
                                    true,
                                    _nativeVbeMode ? "switched to native VBE" : "returned to XLIDE",
                                    _nativeVbeMode
                                ),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "toggleImmediate":
                            ToggleNativeImmediate();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(
                                    true,
                                    _nativeImmediateOpen
                                        ? "opened native Immediate window"
                                        : "hid native Immediate window",
                                    _nativeImmediateOpen
                                ),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        default:
                            return HostError(
                                $"unknown action {frameAction}; use close, show, native, xlide, toggleNative, or toggleImmediate"
                            );
                    }
                }

            case "update":
                {
                    // THE SELF-UPDATER, one brain with the Check for updates dialog: the same state the
                    // dialog draws, and the same actions its buttons press. Bare, the state; with an
                    // action, the action is begun and the state answered AT ONCE - a check or a
                    // download runs off the host thread and a caller polls the bare GET for the
                    // outcome, which is what the dialog does too.
#if DEBUG
                    // The harness points the updater at a loopback feed serving a release of its own,
                    // so the whole path - feed, digest, download, launch - is driven without GitHub or
                    // a real installer. A debug door only: a shipped build reads GitHub and nothing
                    // else, and UpdateSource.Loopback refuses any address that is not 127.0.0.1.
                    if (request.Query.TryGetValue("feed", out var feed))
                    {
                        if (feed.Length == 0)
                        {
                            _updateSource = Xlide.Vbe.Core.Updates.UpdateSource.GitHub;
                        }

                        else
                        {
                            try
                            {
                                _updateSource = Xlide.Vbe.Core.Updates.UpdateSource.Loopback(new Uri(feed));
                            }

                            catch (Exception ex) when (ex is ArgumentException or UriFormatException)
                            {
                                return HostError($"feed must be http://127.0.0.1:<port>/...: {ex.Message.Trim()}");
                            }
                        }
                    }
#endif
                    if (
                        request.Query.TryGetValue("action", out var updateAction)
                        && updateAction.Length > 0
                        && OnUpdateAction(updateAction) is { } updateRefusal
                    )
                    {
                        return HostError(updateRefusal);
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        UpdateState(),
                        DebugJsonContext.Default.UpdateStateReply
                    );
                }

            case "undoRename":
                {
                    // The same path the editor's own Undo Rename takes. Here so a probe can prove a
                    // rename is reversible without driving the page, which is the half a rename test
                    // could never assert before.
                    //
                    // A DESIGNATED DEVIATION: this reaches the session's undo directly and does NOT go
                    // through the page's "Undo Rename" context-menu action, so it proves the operation
                    // is reversible and not that the menu item works. Drive the menu item itself with
                    // act("editorAction", {id: "xlide.undoRename"}) when that is the question.
                    //
                    // What it restored comes back now. It used to answer ran:true whether it had put
                    // six modules back, stopped halfway with the project in neither state, or found
                    // nothing to undo - and the sentence saying which went to the page under a request
                    // id this route invented, where no caller could read it.
                    var undone = UndoRename(0);
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugUndoRenameReply(undone.Undone, undone.From, undone.To, undone.Modules, undone.Stopped),
                        DebugJsonContext.Default.DebugUndoRenameReply
                    );
                }

            case "breakpoints":
                {
                    // Reading what is set. There has been a way to SET a breakpoint since the door
                    // landed and no way to ask what is set, which makes every debugger assertion a
                    // matter of remembering what the test did rather than looking (2026-08-07).
                    // Reported from the record's own spellings, not from the key. The key is
                    // lowercased so that two workbooks holding Helpers and helpers are holding the
                    // same module, and a first version handed that key back: the route answered
                    // `helpers @ renamefixture.xlsm`, so a caller comparing against the name on
                    // screen matched nothing. A door that mangles its own answers is worse than one
                    // that refuses (2026-08-08).
                    var rows = _breakpoints.Values
                        .Where(record => record.Lines.Count > 0)
                        .OrderBy(record => record.Project, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(record => record.Module, StringComparer.OrdinalIgnoreCase)
                        .Select(record => new DebugBreakpointRow(record.Module, record.Project, [.. record.Lines]))
                        .ToArray();

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugBreakpointsReply(rows, _lastPublishedMode),
                        DebugJsonContext.Default.DebugBreakpointsReply
                    );
                }

            case "settings":
                {
                    // Read them, or change one without restating the rest.
                    //
                    // The page's own update takes the WHOLE settings object, so changing one thing
                    // from a harness meant spelling out all seven and getting a default wrong in the
                    // process. Here a caller names what it wants changed and everything else stands.
                    var settings = _settings;

                    if (request.Query.Count > 0)
                    {
                        // The current value is the fallback, which is what "name what you want
                        // changed and everything else stands" means when a value cannot be read.
                        bool Flag(string name, bool current) => AddInSession.Flag(request, name, current);

                        // FROM THE CURRENT RECORD, not a fresh one: `new ProductSettings { ... }`
                        // names the queryable fields and zeroes the rest, so changing the indent
                        // size over the door wiped the developer's api.enabled answer and the
                        // analyzer rule overrides. Same absent-means-unchanged rule as the page's
                        // updateSettings, same fix.
                        settings = (settings with
                        {
                            BlockLayout = request.Query.TryGetValue("blockLayout", out var layout)
                                ? layout
                                : settings.BlockLayout,
                            ContinueCommentOnNewline = Flag(
                                "continueCommentOnNewline",
                                settings.ContinueCommentOnNewline
                            ),
                            MirrorCommentSpacing = Flag("mirrorCommentSpacing", settings.MirrorCommentSpacing),
                            InsertOptionExplicit = Flag("insertOptionExplicit", settings.InsertOptionExplicit),
                            TreeFollowsEditor = Flag("treeFollowsEditor", settings.TreeFollowsEditor),
                            FormatIndentSize = request.Query.TryGetValue("formatIndentSize", out var indent)
                                && int.TryParse(indent, out var asked)
                                ? asked
                                : settings.FormatIndentSize,
                            SyncEngine = request.Query.TryGetValue("syncEngine", out var planner)
                                ? planner
                                : settings.SyncEngine,
                            DesignerSnap = request.Query.TryGetValue("designerSnap", out var snapMode)
                                ? snapMode
                                : settings.DesignerSnap,
                            DesignerGridSize = request.Query.TryGetValue("designerGridSize", out var grid)
                                && int.TryParse(grid, out var gridAsked)
                                ? gridAsked
                                : settings.DesignerGridSize,
                            ExplorerView = request.Query.TryGetValue("explorerView", out var view)
                                ? view
                                : settings.ExplorerView,
                            ExplorerSort = request.Query.TryGetValue("explorerSort", out var sort)
                                ? sort
                                : settings.ExplorerSort,
                            ApplyAttributesOnSave = Flag("applyAttributesOnSave", settings.ApplyAttributesOnSave),
                            Theme = request.Query.TryGetValue("theme", out var theme) ? theme : settings.Theme,
                            UpdateCheckOnStart = Flag("updateCheckOnStart", settings.UpdateCheckOnStart),
                            CodeLens = Flag("codeLens", settings.CodeLens),
                            VimMode = Flag("vimMode", settings.VimMode),
                            EditorFontFamily = request.Query.TryGetValue("editorFontFamily", out var fontFamily)
                                ? fontFamily
                                : settings.EditorFontFamily,
                            ToolbarPinnedCommands = request.Query.TryGetValue(
                                "toolbarPinnedCommands",
                                out var pinnedRaw
                            )
                                ? (string.IsNullOrWhiteSpace(pinnedRaw)
                                    ? null
                                    : pinnedRaw
                                        .Split(
                                            [',', ';'],
                                            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                        )
                                        .ToList())
                                : settings.ToolbarPinnedCommands,
                            EditorKeybindings = request.Query.TryGetValue("editorKeybindings", out var keybindingsRaw)
                                ? (string.IsNullOrWhiteSpace(keybindingsRaw)
                                    ? null
                                    : ParseKeybindingsQuery(keybindingsRaw))
                                : settings.EditorKeybindings,
                            IndentGuideStyle = request.Query.TryGetValue("indentGuideStyle", out var indentGuide)
                                ? indentGuide
                                : settings.IndentGuideStyle,
                            ExplorerHideProblemBadges = Flag(
                                "explorerHideProblemBadges",
                                settings.ExplorerHideProblemBadges
                            ),
                            ExplorerPinPersonalToBottom = Flag(
                                "explorerPinPersonalToBottom",
                                settings.ExplorerPinPersonalToBottom
                            ),
                            ExplorerPersonalWorkbookMode = request.Query.TryGetValue(
                                "explorerPersonalWorkbookMode",
                                out var personalMode
                            )
                                ? personalMode
                                : request.Query.ContainsKey("explorerPinPersonalToBottom")
                                    ? (Flag("explorerPinPersonalToBottom", settings.ExplorerPinPersonalToBottom)
                                        ? "pinToBottom"
                                        : "noChange")
                                    : settings.ExplorerPersonalWorkbookMode,
                            EditorHideTabProblemBadges = Flag(
                                "editorHideTabProblemBadges",
                                settings.EditorHideTabProblemBadges
                            ),
                            ImmediateFreeEditMode = Flag("immediateFreeEditMode", settings.ImmediateFreeEditMode),
                            SmartEnterOmitNextVariable = Flag(
                                "smartEnterOmitNextVariable",
                                settings.SmartEnterOmitNextVariable
                            ),
                            SmartEnterAutoOnErrorGoto0 = Flag(
                                "smartEnterAutoOnErrorGoto0",
                                settings.SmartEnterAutoOnErrorGoto0
                            ),
                            AutoAlignAsKeywords = Flag("autoAlignAsKeywords", settings.AutoAlignAsKeywords),
                            EditorZoom = request.Query.TryGetValue("editorZoom", out var zoom)
                                && int.TryParse(zoom, out var zoomAsked)
                                ? zoomAsked
                                : settings.EditorZoom,
                            UiFontSize = request.Query.TryGetValue("uiFontSize", out var uiSize)
                                && int.TryParse(uiSize, out var uiSizeAsked)
                                ? uiSizeAsked
                                : settings.UiFontSize,
                            ToolPaneFontSize = request.Query.TryGetValue("toolPaneFontSize", out var toolPaneSize)
                                && int.TryParse(toolPaneSize, out var toolPaneSizeAsked)
                                ? toolPaneSizeAsked
                                : settings.ToolPaneFontSize,
                            Minimap = Flag("minimap", settings.Minimap),
                            IgnoredProjects = request.Query.TryGetValue("ignoredProjects", out var ignoredRaw)
                                ?
                                [
                                    .. ignoredRaw.Split(
                                        [';', '\n'],
                                        StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                    )
                                ]
                                : settings.IgnoredProjects,
                            OutlineAutoExpand = Flag("outlineAutoExpand", settings.OutlineAutoExpand),
                            Language = request.Query.TryGetValue("language", out var language)
                                ? language
                                : settings.Language,
                            LanguageWelcomeDismissed = Flag(
                                "languageWelcomeDismissed",
                                settings.LanguageWelcomeDismissed
                            )
                        }).Normalized();

                        OnSettingsChanged(settings);
                        settings = _settings;
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugSettingsReply(
                            settings.BlockLayout,
                            settings.ContinueCommentOnNewline,
                            settings.MirrorCommentSpacing,
                            settings.InsertOptionExplicit,
                            settings.TreeFollowsEditor,
                            settings.FormatIndentSize,
                            settings.SyncEngine,
                            settings.DesignerSnap,
                            settings.DesignerGridSize,
                            settings.ExplorerView,
                            settings.ApplyAttributesOnSave,
                            settings.ExplorerSort,
                            settings.Theme,
                            settings.UpdateCheckOnStart,
                            settings.CodeLens,
                            settings.VimMode,
                            settings.EditorZoom,
                            settings.UiFontSize,
                            settings.ToolPaneFontSize,
                            settings.Minimap,
                            settings.IgnoredProjects?.ToArray() ?? [],
                            settings.OutlineAutoExpand,
                            settings.Language,
                            settings.LanguageWelcomeDismissed,
                            DetectHostUiLanguage(),
                            settings.EditorFontFamily,
                            Interop.SystemFonts.InstalledMonospace(),
                            settings.ToolbarPinnedCommands?.ToArray() ?? [],
                            settings.EditorKeybindings ?? new(StringComparer.Ordinal),
                            settings.IndentGuideStyle,
                            settings.ExplorerHideProblemBadges,
                            settings.ExplorerPinPersonalToBottom,
                            settings.ExplorerPersonalWorkbookMode ?? "pinToBottom",
                            settings.EditorHideTabProblemBadges,
                            settings.ImmediateFreeEditMode,
                            settings.SmartEnterOmitNextVariable,
                            settings.SmartEnterAutoOnErrorGoto0,
                            settings.AutoAlignAsKeywords,
                            settings.CustomThemes ?? new(StringComparer.Ordinal)
                        ),
                        DebugJsonContext.Default.DebugSettingsReply
                    );
                }

            /*
             * EVERY open workbook, which nothing could ask for.
             *
             * `project` answers about ONE: the one named, or the active one. With two workbooks
             * open there was no way to discover the other's name from the host at all, so a probe
             * either knew it in advance or asked the page's tree, which is the surface's view
             * rather than the object model's. The language suite failed exactly there: it asked
             * `project()`, got whichever workbook happened to be active, and looked for its own
             * fixture's module inside the other one.
             *
             * That matters more here than in most products. Two workbooks holding a module of the
             * same name is a designed case, and three separate defects have lived in it. A suite
             * that cannot name the workbook it means cannot test any of them.
             *
             * The plural of a noun, beside its singular, the way `breakpoints` sits beside
             * `breakpoint`. Cheap on purpose: names and counts, not contents. Ask `project` for
             * what is inside one.
             */
            case "projects":
                {
                    var found = new List<DebugProjectRow>();

                    using (var projects = _editor.GetObject("VBProjects"))
                    {
                        var count = projects?.GetInt32("Count") ?? 0;

                        for (var i = 1; i <= count; i++)
                        {
                            try
                            {
                                using var project = projects!.GetItem(i);

                                if (project is null)
                                {
                                    continue;
                                }

                                var identity = ProjectReader.Identity(project);
                                var display = WorkbookDisplayName(project);

                                // Components counted rather than listed; ForEachRealComponent keeps
                                // the scratch module out of the count and contains an unreadable
                                // entry to itself - this copy's hand-rolled walk sat inside the try
                                // wrapping the whole project, so one bad component dropped the
                                // entire project from the reply.
                                var components = 0;
                                ForEachRealComponent(project, (_, _) => components++);

                                found.Add(
                                    new DebugProjectRow(
                                        display ?? identity.Id,
                                        identity.Id,
                                        components,
                                        string.Equals(
                                            DisplayFromProjectId(_shownProject),
                                            display,
                                            StringComparison.OrdinalIgnoreCase
                                        )
                                    )
                                );
                            }

                            catch (Exception ex)
                            {
                                Log.Info($"projects: entry {i} could not be read ({ex.GetType().Name})");
                            }
                        }
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugProjectsReply([.. found]),
                        DebugJsonContext.Default.DebugProjectsReply
                    );
                }

            case "file" when request.Query.TryGetValue("action", out var fileAction)
                && string.Equals(fileAction, "close", StringComparison.OrdinalIgnoreCase):
                {
                    /*
                     * THE ONE SAFE WAY TO CLOSE A WORKBOOK FROM OUTSIDE. The immediate window used
                     * to be the only route with the reach, and it is the one route that cannot
                     * survive the gesture: its line runs as a procedure IN the active project, so
                     * closing that project's workbook tears the code out from under itself and the
                     * editor dies with it - measured 2026-08-28, one try, one dead Excel (#13). The
                     * evaluator refuses those lines now and points here. This close is a plain COM
                     * call on the host thread with no VBA running, which is exactly the state the
                     * teardown is safe in.
                     *
                     * `saveChanges` is REQUIRED and explicit - the native close asks the developer
                     * this exact question, and a route that picked silently would either lose work
                     * or write a file nobody asked for. NOT named `keep`: this door reserves that
                     * word for dialog protection on every request. A DESIGNATED DEVIATION from the
                     * prompt itself: the caller answers the question in the request instead of
                     * meeting the dialog, which is what makes the route drivable at all. saveChanges
                     * on a never-saved workbook raises the host's own Save As, which the door's
                     * dialog watch then handles like any dialog this door raised.
                     */
                    request.Query.TryGetValue("project", out var closeTarget);

                    if (closeTarget is not { Length: > 0 })
                    {
                        return HostError(
                            "file?action=close needs project=<name>; " + "a close aimed at nothing closes nothing"
                        );
                    }

                    if (
                        !(request.Query.TryGetValue("saveChanges", out var saveWord)
                            && saveWord is "0" or "1" or "true" or "false")
                    )
                    {
                        return HostError(
                            "file?action=close needs saveChanges=0|1 - the same "
                                + "question the native close asks, answered in the request"
                        );
                    }

                    var closeId = ProjectIdFromDisplay(closeTarget);
                    var closeDisplay = closeId is null ? null : DisplayFromProjectId(closeId);
                    using var book = closeDisplay is null ? null : FindWorkbookByDisplay(closeDisplay);

                    if (book is null)
                    {
                        return HostError(
                            $"no open workbook answers to '{closeTarget}'. "
                                + $"Open: {string.Join(", ", _projectNames.Values)}"
                        );
                    }

                    // Word Document.Close takes WdSaveOptions (-1 = wdSaveChanges, 0 = wdDoNotSaveChanges);
                    // Excel Workbook.Close takes a boolean (1/0).
                    var saveIt = saveWord is "1" or "true";
                    var saveArg = saveIt ? (Engine.HostApp.Name == "word" ? -1 : 1) : 0;
                    book.Invoke("Close", saveArg);
                    Log.Info($"workbook: closed {closeDisplay}, changes {(saveIt ? "saved" : "discarded")}");

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugFileReply(true, closeDisplay!, saveIt),
                        DebugJsonContext.Default.DebugFileReply
                    );
                }

            case "project":
                {
                    // What is actually THERE, as opposed to what the surface is showing.
                    //
                    // This is the question a fixture asks twice - once to build and once to check -
                    // and it was the last one that could only be answered by reaching in through
                    // `Workbook.VBProject`, which needs the trust setting. Answered from inside, where
                    // the add-in already is.
                    request.Query.TryGetValue("project", out var wantedProject);

                    if (string.IsNullOrEmpty(wantedProject))
                    {
                        request.Query.TryGetValue("name", out wantedProject);
                    }

                    // A NAMED workbook that does not resolve is refused rather than answered about the
                    // active one. This route is how a fixture asks "what is in this workbook", twice,
                    // and answering about a different one is how a fixture check passes against the
                    // wrong project.
                    if (
                        ResolveNamedProject(wantedProject, out var projectUnknown) is null && projectUnknown is not null
                    )
                    {
                        return HostError(projectUnknown);
                    }

                    using var project = !string.IsNullOrEmpty(wantedProject)
                        ? FindProjectByDisplayName(wantedProject)
                        : FindProjectByDisplayName(_shownProject) ?? _editor.GetObject("ActiveVBProject");

                    if (project is null)
                    {
                        return !string.IsNullOrEmpty(wantedProject)
                            ? HostError($"no open workbook answers to '{wantedProject}'")
                            : HostError("no VBA project is active");
                    }

                    var rows = new List<DebugComponentRow>();

                    // The saved document's attribute headers, which is the only place the
                    // default-instance flag can be read from - and therefore the only way a caller
                    // can see why the analyzer did or did not report a bare class name. Read once
                    // for the whole walk; null throughout for a project never saved.
                    var savedHeaders = Xlide.Vbe.Core.Vba.SavedModules.For(Engine.ProjectReader.SavedPathOf(project));
                    var projectIdentity = ProjectReader.Identity(project).Id;

                    // A pane exists once the module has been LOOKED at. Reading CodePane would
                    // create one, which would make asking the question change the answer, so this
                    // asks the open list instead.
                    //
                    // ONCE, before the walk. It was read inside it, a whole pass over the editor's
                    // panes for every component: 112 components with their panes open held the host
                    // thread past the three seconds a request waits, every time, so a project that
                    // size could not be read at all (the chaos walk, 2026-12-04). And BY PROJECT: a
                    // module of the same name open in another workbook is not this one open.
                    var projectDisplay = DisplayFromProjectId(projectIdentity);
                    var openHere = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                    foreach (var pane in ReadOpenModules() ?? [])
                    {
                        if (
                            pane.Project is null
                                || string.Equals(pane.Project, projectDisplay, StringComparison.OrdinalIgnoreCase)
                        )
                        {
                            openHere.Add(pane.Name);
                        }
                    }

                    ForEachRealComponent(
                        project,
                        (component, name) =>
                        {
                            var type = component.GetInt32("Type");
                            using var code = component.GetObject("CodeModule");
                            var open = openHere.Contains(name);

                            rows.Add(
                                new DebugComponentRow(
                                    name,
                                    ComponentKind(type),
                                    type,
                                    code?.GetInt32("CountOfLines") ?? 0,
                                    open,
                                    // Asked for a CLASS and nothing else, exactly as the seed asks it: a
                                    // document and a form have a default instance by their kind and a
                                    // standard module cannot have one, so the flag is only ever consulted
                                    // here, and answering it for the others would invite reading it as one.
                                    type
                                        == 2
                                        ? savedHeaders?.PredeclaredIdOf(name)
                                        : null,
                                    // The folder its annotation names, the same answer the tree draws (#23).
                                    FolderOf(projectIdentity, component, name),
                                    // What the seed calls a document module's object, from the same cache.
                                    type
                                        == 100
                                        ? ProjectReader.DocumentTypeOf(projectIdentity, name, component)
                                        : null
                                )
                            );
                        }
                    );

                    // The identity of the project THIS REPLY DESCRIBES, read off that project.
                    //
                    // It used to be DisplayFromProjectId(_shownProject) - the workbook the surface
                    // happened to be showing - so asking about the second workbook answered with the
                    // second workbook's components under the FIRST workbook's id. The reply
                    // contradicted itself, and a caller doing the obvious thing (read `projectId`,
                    // pass it to `pane` or `module`) was then addressing the wrong workbook while
                    // holding a reply that looked right.
                    //
                    // That is why the two-workbook state could never be set up from a script, which
                    // is why every defect in this class - navigation, tab labels, breakpoints - had
                    // to be found by hand (2026-08-07).
                    // Through DisplayFromProjectId, so the shape is unchanged: the field carries the
                    // workbook FILE NAME, which is the form every route's `project=` argument takes.
                    // The raw identity is a full path, and handing that back would fix the wrong
                    // project only to make the value unusable.
                    var identity = ProjectReader.Identity(project);
                    var references = ProjectReader.ReferencesOf(project, out var referencesComplete);

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugProjectReply(
                            project.GetString("Name") ?? string.Empty,
                            DisplayFromProjectId(identity.Id),
                            project.GetInt32("Mode"),
                            [.. rows],
                            // The seed's own reader, not a second walk: what a caller is shown here
                            // is what the analyzer was told, which is the only version of this fact
                            // worth having when the question is why a finding is on screen.
                            [
                                .. references.Select(
                                    one => new DebugReferenceRow(
                                        one.Name,
                                        one.LibraryId,
                                        one.Broken,
                                        one.IsProject,
                                        one.IsProject && one.FullPath.Length > 0 ? one.FullPath : null
                                    )
                                )
                            ],
                            referencesComplete
                        ),
                        DebugJsonContext.Default.DebugProjectReply
                    );
                }

            case "documents":
                {
                    // What the surface actually HOLDS, as opposed to what the strip draws. A module
                    // with a tab and no text is the state most of a workspace is in, and it is what
                    // an empty peek window and a blank pane both turned out to be.
                    var rows = _editorSurface?.DocumentTable
                        .Select(
                            row => new DebugDocumentRow(row.Module, row.Project, row.Lines, row.Unwritten, row.Active)
                        )
                        .ToArray()
                        ?? [];

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugDocumentsReply(rows, _editorSurface?.Module),
                        DebugJsonContext.Default.DebugDocumentsReply
                    );
                }

            case "command" when request.Query.TryGetValue("name", out var name) && name.Length > 0:
                {
                    var command = VbeCommands.ForName(name);

                    if (command == 0)
                    {
                        return HostError($"unknown command name {name}");
                    }

                    var outcome = ExecuteEditorCommand(command);
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugCommandReply(outcome.Ran, command, outcome.Detail),
                        DebugJsonContext.Default.DebugCommandReply
                    );
                }

            case "breakpoint" when request.Query.TryGetValue("module", out var module)
                && module.Length > 0
                && request.Query.TryGetValue("line", out var lineText)
                && int.TryParse(lineText, out var breakLine)
                && breakLine >= 1:
                {
                    // The same manner a person uses: go to the line, toggle there. This is what
                    // makes break mode a harness-reachable state, the regression net the
                    // debugger milestone needs before it starts.
                    //
                    // state=on|off makes it IDEMPOTENT, which is what a script wants: the bare
                    // toggle cost a live run its breakpoint when a retry cleared what the first
                    // call had set (2026-08-06). Without the argument it still toggles, the way
                    // the key does.
                    request.Query.TryGetValue("project", out var project);
                    request.Query.TryGetValue("state", out var wanted);

                    // A NAVIGATION THAT DID NOT ARRIVE MUST NOT BE TOGGLED OVER. Everything below
                    // reads and writes "the shown module", which the GoTo is what makes correct; when
                    // it finds no pane the shown module is whatever was there before, so the
                    // breakpoint is read from one module and set on another, and the reply names the
                    // line the caller asked for either way.
                    if (GoTo(module, breakLine, 1, project) is { } lost)
                    {
                        return HostError(lost);
                    }

                    // Read against the module the GoTo above has just made the shown one, in the
                    // workbook it belongs to. Keyed by name alone this read the TWIN's record when
                    // two workbooks shared the module name, so `state=on` saw a breakpoint that was
                    // not there and did nothing.
                    var alreadySet = _editorSurface?.Module is { } shownModule
                        && BreakpointsFor(shownModule).Contains(breakLine);

                    if (_editorSurface?.Module is { } queuedModule && _pendingUserBreakpointToggles.Count > 0)
                    {
                        var queuedCount = _pendingUserBreakpointToggles.Count(
                            entry => string.Equals(entry.Component, queuedModule, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                                && entry.Line == breakLine
                        );

                        if ((queuedCount & 1) == 1)
                        {
                            alreadySet = !alreadySet;
                        }
                    }

                    // A STATE THIS DOES NOT KNOW IS REFUSED, not quietly taken as a toggle.
                    //
                    // Absent means toggle, which is the documented default and what the glyph margin
                    // sends. But `state=set` - a perfectly reasonable guess at the vocabulary, and one
                    // this author made - used to fall into that same default, so asking twice for a
                    // breakpoint to BE set left it clear, and nothing said the word had not been
                    // understood. That is the trap the analyzer's own host contract names for
                    // `moduleKind`: an unrecognised string that degrades silently is worse than one
                    // that fails, because the caller is told it worked.
                    if (wanted is { Length: > 0 } && wanted is not ("on" or "off"))
                    {
                        return HostError(
                            $"'{wanted}' is not a breakpoint state; pass on, off, " + "or leave it out to toggle"
                        );
                    }

                    var shouldSet = wanted switch
                    {
                        "on" => true,
                        "off" => false,
                        _ => !alreadySet
                    };

                    var toggleOutcome = BreakpointToggleOutcome.Applied;

                    if (shouldSet != alreadySet)
                    {
                        toggleOutcome = ToggleBreakpointOutcome(breakLine);
                    }

                    // The record as it stands NOW, not the state that was asked for. ToggleBreakpoint
                    // declines a line the editor will not carry one on - a blank line, a declaration -
                    // and the decline reaches the surface as a notice, so answering `wanted` here
                    // reported a breakpoint on lines that have never held one. When queued for the
                    // next poll tick (because another toggle was already posted on this tick), the
                    // toggle was accepted and will apply on the next tick.
                    var nowSet = toggleOutcome == BreakpointToggleOutcome.Queued
                        ? shouldSet
                        : (_editorSurface?.Module is { } afterModule
                            && BreakpointsFor(afterModule).Contains(breakLine));

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugCommandReply(
                            nowSet,
                            VbeCommands.Command.ToggleBreakpoint,
                            nowSet == shouldSet
                                ? (nowSet ? "the breakpoint is set" : "the breakpoint is clear")
                                : $"the editor would not put a breakpoint on line {breakLine}"
                        ),
                        DebugJsonContext.Default.DebugCommandReply
                    );
                }

            case "module" when request.Query.TryGetValue("name", out var moduleName) && moduleName.Length > 0:
                {
                    request.Query.TryGetValue("project", out var projectDisplay);
                    var projectId = ResolveNamedProject(projectDisplay, out var moduleUnknown);

                    if (moduleUnknown is not null)
                    {
                        return HostError(moduleUnknown);
                    }

                    if (request.Body.Length > 0)
                    {
                        // A write goes through the session's own writer, so it carries everything
                        // a host rewrite carries: the baseline bookkeeping and the engine's
                        // live-copy correction (the stale-problems lesson). Passing clearUnwritten: true
                        // reconciles any stale unwritten buffer on the editor surface so a deferred
                        // flush cannot later overwrite this API write (#375).
                        var targetProjectId = ResolveModuleTargetProject(moduleName, projectId, out var writeAmbiguous);

                        if (writeAmbiguous is not null)
                        {
                            return HostError(writeAmbiguous);
                        }

                        var complaint = WriteModule(
                            moduleName,
                            request.Body,
                            out var writeOutcome,
                            targetProjectId,
                            hostRewrite: true,
                            clearUnwritten: true
                        );
                        return complaint is null
                            ? System.Text.Json.JsonSerializer.Serialize(
                                new DebugModuleWriteReply(
                                    true,
                                    0,
                                    string.Empty,
                                    moduleName,
                                    writeOutcome.ProjectDisplay,
                                    writeOutcome.ProjectId,
                                    writeOutcome.Round,
                                    writeOutcome.SyncedBuffer
                                ),
                                DebugJsonContext.Default.DebugModuleWriteReply
                            )
                            : HostError(complaint);
                    }

                    // live=1 reads the SURFACE's copy rather than the workbook's.
                    //
                    // They differ for as long as the developer has typed and the write-back timer has
                    // not fired, which is exactly the window every typing behaviour lives in: smart
                    // Enter, comment continuation and auto-indent all produce text that only exists in
                    // the editor until it is written. Without this there was no way to read what
                    // typing produced, so those features could only be checked by eye (2026-08-08).
                    if (Flag(request, "live"))
                    {
                        string? live;
                        string? liveProject = null;
                        var liveAmbiguous = false;

                        if (projectId is not null)
                        {
                            liveProject = DisplayFromProjectId(projectId);
                            live = _editorSurface?.TextOf(moduleName, liveProject);
                        }

                        else
                        {
                            var shownDisplay = DisplayFromProjectId(_shownProject);
                            live = shownDisplay is not null ? _editorSurface?.TextOf(moduleName, shownDisplay) : null;

                            if (live is not null)
                            {
                                liveProject = shownDisplay;
                            }

                            else if (_editorSurface is not null)
                            {
                                live = _editorSurface.TextOf(moduleName, null, out liveProject, out liveAmbiguous);
                            }
                        }

                        if (liveAmbiguous)
                        {
                            return HostError(
                                $"'{moduleName}' is open in multiple projects; pass project= to choose one."
                            );
                        }

                        var liveProjectId = projectId ?? ProjectIdFromDisplay(liveProject);
                        return live is null
                            ? HostError($"the surface holds no text for {moduleName}")
                            : System.Text.Json.JsonSerializer.Serialize(
                                new DebugModuleReply(moduleName, liveProject, live, liveProjectId),
                                DebugJsonContext.Default.DebugModuleReply
                            );
                    }

                    var readProjectId = ResolveModuleTargetProject(moduleName, projectId, out var readAmbiguous);

                    if (readAmbiguous is not null)
                    {
                        return HostError(readAmbiguous);
                    }

                    using var found = FindComponent(moduleName, readProjectId, out var foundProject);
                    var source = found is null ? null : ProjectReader.ReadSource(found);
                    return source is null
                        ? HostError($"no module named {moduleName}")
                        : System.Text.Json.JsonSerializer.Serialize(
                            new DebugModuleReply(moduleName, DisplayFromProjectId(foundProject), source, foundProject),
                            DebugJsonContext.Default.DebugModuleReply
                        );
                }

            case "caret" when request.Query.TryGetValue("line", out var caretLineText)
                && int.TryParse(caretLineText, out var caretLine)
                && caretLine >= 1:
                {
                    // Aiming, not scrolling. Every editor command acts on the caret - the host
                    // syncs it into the native pane first - so a Run or a Step meant for one
                    // procedure has to put the caret inside it, and revealLine cannot: pressing
                    // Run with the caret on line 1 opens the editor's Macros dialog and waits
                    // (2026-08-06). An optional module navigates there first.
                    var caretColumn = request.Query.TryGetValue("column", out var columnText)
                        && int.TryParse(columnText, out var parsedColumn)
                        ? parsedColumn
                        : 1;

                    if (request.Query.TryGetValue("module", out var caretModule) && caretModule.Length > 0)
                    {
                        // A navigation that finds no pane leaves the caret in the module already
                        // shown, and this route answered ok over it. The caller's next act is
                        // usually Run, Step or a breakpoint, all of which then land somewhere the
                        // caller did not ask for and believes they did not go.
                        request.Query.TryGetValue("project", out var caretProject);

                        if (GoTo(caretModule, caretLine, caretColumn, caretProject) is { } lost)
                        {
                            return HostError(lost);
                        }
                    }

                    _editorSurface?.SetCaret(caretLine, caretColumn);
                    return HostOk("the caret was set");
                }

            case "placement":
                RefreshSurfacePlacement();
                return HostOk();

            default:
                /*
                 * "UNKNOWN ROUTE" IS OFTEN A LIE, and it sends the reader to the wrong place.
                 *
                 * Seventeen of the cases above are guarded on their arguments -- `case "caret"
                 * when the line parses`, and so on -- and a guard that does not hold falls through
                 * to here. So calling a route that exists, with an argument it will not accept,
                 * is answered by being told the route does not exist. Measured 2026-08-07:
                 * `caret?line=-1` answered "unknown route caret", and the next minute was spent
                 * looking for a spelling mistake in a name that was spelled correctly.
                 *
                 * Naming both possibilities costs nothing and points at the argument, which is
                 * what it is nearly always going to be: a route name is copied from the docs and
                 * an argument is computed.
                 */
                return HostError(
                    $"no route '{request.Route}' accepted this request. Either there is no such "
                        + "route, or there is and its required arguments were missing or rejected: "
                        + "many routes are guarded on theirs. "
                        + $"Given: {(request.Query.Count == 0 ? "(no arguments)" : string.Join(", ", request.Query.Select(pair => $"{pair.Key}={pair.Value}")))}"
                );
        }
    }

    private static Dictionary<string, string>? ParseKeybindingsQuery(string raw)
    {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);

        foreach (var pair in raw.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var eq = pair.IndexOf('=');

            if (eq <= 0)
            {
                continue;
            }

            var id = pair[..eq].Trim();
            var value = pair[(eq + 1)..].Trim();

            if (id.Length > 0)
            {
                map[id] = value;
            }
        }

        return map.Count > 0 ? map : null;
    }
}
