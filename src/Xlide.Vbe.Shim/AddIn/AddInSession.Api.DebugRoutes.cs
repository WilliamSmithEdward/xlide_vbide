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

                        if (caretLine >= 1 && caretColumn > 1)
                        {
                            (caretColumn, _) = FromVbeByteSelection(
                                codeModule,
                                caretLine,
                                caretColumn,
                                caretLine,
                                caretColumn
                            );
                        }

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

            default:
                if (TryAnswerDebugUiRoute(request) is { } uiReply)
                {
                    return uiReply;
                }

                if (TryAnswerDebugProjectRoute(request) is { } projectReply)
                {
                    return projectReply;
                }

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
}
