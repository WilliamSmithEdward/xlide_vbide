using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

/// <summary>
/// One connected lifetime of the add-in inside one editor instance.
///
/// The session owns every resource that must be released before the host tears down: automation
/// references, window hooks, tool windows, and the engine connection. It is stopped from
/// OnBeginShutdown, which is the last moment at which touching the object model is safe.
/// </summary>
internal sealed partial class AddInSession : IDisposable
{
    private readonly DispatchObject _editor;

    /// <summary>
    /// The editor's own object for this add-in. Held because it is what the editor would want back
    /// to create a tool window, and released at shutdown like everything else.
    ///
    /// No tool window is created. The editor will not size one in any state: setting a width or a
    /// height throws whether the window floats or is docked, docking one produces a band six pixels
    /// high with a negative client area, and its contents do not follow when the user resizes it.
    /// A panel in one is either invisible or a stub floating over the code. The product's panels
    /// live in the editing surface, which owns its own layout completely.
    /// </summary>
    private readonly DispatchObject? _addIn;
    private CodePaneTracker? _codePanes;

    /// <summary>
    /// The pane tracker held while this product removes or imports a component, and replayed
    /// once after: see CodePaneTracker.Hold. Nothing to hold before the tracker exists.
    /// </summary>
    private IDisposable HoldCodePanes() => _codePanes?.Hold() ?? NoHold.Instance;

    /// <summary>ModuleSyncService.Apply under that hold: an apply removes and imports components.</summary>
    private SyncApplyResult ApplySyncHeld(
        DispatchObject project,
        SyncPlan plan,
        IReadOnlySet<string> selected,
        ModuleSyncService.WriteModuleText write,
        bool adjustFolderAnnotations = false
    )
    {
        using (HoldCodePanes())
        {
            return ModuleSyncService.Apply(project, plan, selected, write, adjustFolderAnnotations);
        }
    }

    private sealed class NoHold : IDisposable
    {
        public static readonly NoHold Instance = new();

        public void Dispose() { }
    }

    private AnalysisService? _analysis;
    private CancellationTokenSource? _hoverCts;
    private ImmediateEvaluator? _immediate;
    private ImmediateReader? _immediateReader;
    private bool _immediateEvaluationBusy;
    private bool _windowsHidden;
    private EditorSurface? _editorSurface;
    private HostChrome? _hostChrome;
    private readonly Core.Editor.HostLocalizer _hostLocalizer = new(Interop.ShimModule.SharedDirectory);

    private string HostText(string key, string englishFallback, params (string Name, string Value)[] replacements) =>
        _hostLocalizer.Format(_settings.EffectiveLanguage, key, englishFallback, replacements);

    // VBE7's main frame (wndclass_desked_gsk) converts caption updates through the active ANSI
    // code page internally even when IsWindowUnicode reports true, so always guard against ????
    // mojibake using GetACP() before writing to the title bar.
    private string HostTitleText(
        string key,
        string englishFallback,
        params (string Name, string Value)[] replacements
    ) =>
        _hostLocalizer.FormatForAnsi(
            _settings.EffectiveLanguage,
            key,
            englishFallback,
            Core.Vba.AnsiText.For((int)Win32.GetACP()),
            replacements
        );

    /// <summary>
    /// The most recent findings for every module, kept so a module can be decorated the moment it
    /// is shown. Analysis runs per project and the surface shows one module at a time, so without
    /// this a module opened between two passes carries no squiggles until the next one.
    /// </summary>
    private IReadOnlyList<Finding> _findings = [];

    /// <summary>
    /// The VBE validates a line when the caret leaves it. While the developer is typing on a
    /// line, verdicts touching it are held out of every publish; the caret settling elsewhere
    /// releases the hold and republishes from the unfiltered findings above - no re-analysis.
    /// </summary>
    private readonly ActiveLineHold _activeLineHold = new();

    /// <summary>
    /// What each module read back as the last time this add-in wrote it, keyed by
    /// <see cref="WrittenKey"/> - one baseline per (workbook, module), never per bare name.
    ///
    /// This is the baseline a later comparison is made against, and it is deliberately not the
    /// surface's text. The editor rewrites what it is given as it takes a module in: it completes
    /// a procedure's parentheses, inserts the blank body of one, and respells keywords. Comparing
    /// the module against the surface would see all of that as a change and pull it back into the
    /// document, on top of somebody who is still typing. Comparing it against this sees only what
    /// changed the module after we wrote it, which is what "something else changed it" means.
    ///
    /// The workbook is part of the key because the baseline feeds the line-diff write: with two
    /// workbooks' Module1 both live (decision 12), a name-keyed baseline would diff one module
    /// against the other's text and write the resulting merge over real code.
    /// </summary>
    private readonly Dictionary<string, string> _writtenModules = new(StringComparer.Ordinal);

    /// <summary>The written-baseline key: a module of one workbook, by lowercased display name.</summary>
    private static string WrittenKey(string component, string? projectDisplay) =>
        $"{(projectDisplay ?? string.Empty).ToLowerInvariant()}\0{component.ToLowerInvariant()}";

    /// <summary>
    /// The last thing said about a module's write, so it is said once rather than every debounce.
    ///
    /// The write-back fires on a pause in typing, so a module carrying a line the editor will not
    /// hold is refused again on every pause. The complaint is worth one notice, not one per pause:
    /// the second is the same sentence and the tenth is in the way of the work. Cleared when the
    /// module writes, so the next real problem is announced.
    /// </summary>
    private readonly Dictionary<string, string> _saidAboutWrite = new(StringComparer.Ordinal);

    /// <summary>
    /// The last thing said about a module losing a character to the host's code page.
    ///
    /// Its own record rather than a row in the one above, because it is not cleared by the write
    /// succeeding: that write DID succeed, with a character converted, and the surface goes on
    /// holding the original, so every later write-back finds the same loss. Saying it again each
    /// time would be exactly the repetition the other record exists to prevent.
    /// </summary>
    private readonly Dictionary<string, string> _saidAboutConversion = new(StringComparer.Ordinal);

    /// <summary>
    /// Identity of the project whose module the surface is showing, or null when it could not
    /// be told. This is the tie-break for every bare module name that reaches the session while
    /// the page's protocol still speaks in names alone: the module being edited outranks a
    /// same-named module in another workbook.
    /// </summary>
    private string? _shownProject;

    /// <summary>When an unknown project last triggered a full pass, so two quick shows cost one.</summary>
    private long _lastUnknownProjectPass;
    private string? _lastUnknownProjectId;

    private void EnsureProjectKnownForSymbols(string? projectId, string? reasonModule = null)
    {
        if (projectId is not { Length: > 0 } || _analysis is not { } analysis)
        {
            return;
        }

        analysis.NoteProjectWantedForSymbols(projectId);

        if (
            analysis.EngineIsUp
            && !analysis.KnowsProject(projectId)
            && (!string.Equals(_lastUnknownProjectId, projectId, StringComparison.OrdinalIgnoreCase)
                || Environment.TickCount64 - _lastUnknownProjectPass > 2000)
        )
        {
            _lastUnknownProjectId = projectId;
            _lastUnknownProjectPass = Environment.TickCount64;

            if (reasonModule is { Length: > 0 })
            {
                Log.Info($"analysis: {reasonModule}'s project is new, analysing everything");
            }

            analysis.Reanalyse();
        }
    }

    private void PublishAnalysisStatus(AnalysisEngineState? explicitState = null)
    {
        var state = explicitState ?? _analysis?.EngineState ?? AnalysisEngineState.Unavailable;
        var token = state switch
        {
            AnalysisEngineState.Starting => "starting",
            AnalysisEngineState.Ready => "ready",
            AnalysisEngineState.Restarting => "restarting",
            _ => "unavailable"
        };
        var detail = state == AnalysisEngineState.Unavailable ? _analysis?.LastStartFailureDetail : null;
        _editorSurface?.ShowAnalysisStatus(token, detail);
    }

    /// <summary>The developer's settings, loaded once per session and written on every change.</summary>
    private ProductSettings _settings = ProductSettings.Default;
    private bool _hotkeyRecording;
    private string _savedSettingsJson = ProductSettings.Default.ToJson();
    private string _savedSyncJson = SyncSettings.Empty.ToJson();
    private static readonly UserStateStore UserPreferences = new(PreferencesDataRoot());

    /// <summary>Where the settings live: beside the logs, hand-editable, growable.</summary>
    private static string SettingsPath => UserPreferences.PathFor(UserStateStore.SettingsFile);

    private ProductSettings LoadSettings()
    {
        try
        {
            var raw = UserPreferences.Read(UserStateStore.SettingsFile);
            var settings = ProductSettings.Parse(raw);

            if (ProductSettings.TryBuildPreMigrationBaseline(raw, settings, out var baselineJson))
            {
                try
                {
                    var merged = UserPreferences.ApplyChanges(
                        UserStateStore.SettingsFile,
                        baselineJson,
                        settings.ToJson()
                    );
                    settings = ProductSettings.Parse(merged);
                    _savedSettingsJson = settings.ToJson();
                    Log.Info("settings: persisted one-time Code Style v1 -> v2 schema migration");
                    return settings;
                }

                catch (Exception ex)
                {
                    Log.Info($"settings: Code Style v2 migration could not be written on load ({ex.GetType().Name})");
                    _savedSettingsJson = baselineJson;
                    return settings;
                }
            }

            _savedSettingsJson = settings.ToJson();
            return settings;
        }

        catch (Exception ex)
        {
            Log.Info($"settings: could not be read, using defaults ({ex.GetType().Name})");
            return ProductSettings.Default;
        }
    }

    /// <summary>
    /// A change from the page's dialog: adopted, written through, and echoed back - the echo is
    /// the page's confirmation that the choice will survive the session.
    /// </summary>
    private void OnResetAllSettings()
    {
        ResetUiLayout();
        UserPreferences.RemoveValue(UserStateStore.UiFile, "debugInlineValues");
        OnSettingsChanged(
            ProductSettings.Default with
            {
                LanguageWelcomeDismissed = _settings.LanguageWelcomeDismissed,
                CodeStyleWelcomeDismissed = _settings.CodeStyleWelcomeDismissed
            }
        );
    }

    private void OnSettingsChanged(ProductSettings updated)
    {
        var previousIgnored = _settings.IgnoredProjects;
        var previousCallStackMode = _settings.CallStackMode;
        _settings = updated.Normalized();
        SaveSettings();

        // The analyzer's copy of the machine-wide rule choices follows the record wherever the
        // change came from - the dialog, the door, or a hand edit adopted at the next change.
        // After the save, which merges in what another Office session wrote to the file, so the
        // analysis goes on with the record the file now holds.
        _analysis?.UseSeverityOverrides(_settings.AnalysisRuleSeverityOverrides);
        _analysis?.UseIgnoredProjects(_settings.IgnoredProjects);
        _analysis?.UseLocale(_settings.EffectiveLanguage);
        Log.Info(
            $"settings: saved (blockLayout {_settings.BlockLayout}"
                + $", continueComment {_settings.ContinueCommentOnNewline}"
                + $", mirrorSpacing {_settings.MirrorCommentSpacing}"
                + $", language {(_settings.Language.Length > 0 ? _settings.Language : "unset->en")})"
        );

        ScaleInterface();
        _editorSurface?.ShowSettings(_settings, DetectHostUiLanguage(), SuppressLanguageWelcome());
        _browserPalette?.ShowTheme(FramesLight(), _pageShowsTheme, _settings.EffectiveLanguage);
        RefreshWindowTitle();
        _nativeReturnBanner?.SetLabel(
            HostText("ui.vbide.native.returnToXlide", "Return to XLIDE"),
            Core.Editor.HostLocalizer.IsRtl(_settings.EffectiveLanguage)
        );

        if (_nativeVbeMode && _nativeReturnBanner is { IsVisible: true })
        {
            _nativeReturnBanner.Follow(_frame, visible: _frame != 0 && Win32.IsWindowVisible(_frame));
        }

        RefreshAttributeFindingsForSeverityOverrides();

        if (!string.Equals(previousCallStackMode, _settings.CallStackMode, StringComparison.OrdinalIgnoreCase))
        {
            RefreshCallStackForModeChange();
        }

        if (!ProductSettings.SameIgnoredProjects(previousIgnored, _settings.IgnoredProjects))
        {
            ForgetIgnoredAttributeState();
            PublishProjects();
            PublishTests();
            PublishTags(refresh: true);
            _analysis?.Reanalyse();
        }
    }

    private bool IsProjectIgnored(string? projectId, string? displayName = null, string? projectName = null) =>
        _settings.IsProjectIgnored(
            projectId,
            displayName ?? (projectId is not null ? DisplayFromProjectId(projectId) : null),
            projectName ?? (projectId is not null ? _projectVbaNames.GetValueOrDefault(projectId) : null)
        );

    private void SetProjectIgnored(string? display, bool ignore)
    {
        using var project = FindProjectByDisplayName(display);

        if (project is null)
        {
            _editorSurface?.Notify("That VBA project is no longer open.");
            return;
        }

        var (identity, ownDisplay) = ProjectReader.Identity(project);
        var projectName = project.GetString("Name");
        var effectiveDisplay = string.IsNullOrWhiteSpace(display) ? ownDisplay : display;
        var savedPath = ProjectReader.SavedPathOf(project);
        // Never persist a bare generic default VBA project name ("VBAProject" / "Project") for
        // an unsaved workbook; fall back to its session identity so other workbooks are unaffected (#567).
        var entry = savedPath is { Length: > 0 }
            ? savedPath
            : ProductSettings.IsGenericDefaultProjectName(effectiveDisplay) ? identity : effectiveDisplay;

        var current = _settings.IgnoredProjects is { Count: > 0 } list ? new List<string>(list) : [];

        if (ignore)
        {
            if (!ProductSettings.IsProjectIgnored(current, identity, effectiveDisplay, projectName))
            {
                current.Add(entry);
            }

            if (!string.Equals(_shownProject, identity, StringComparison.OrdinalIgnoreCase))
            {
                _analysis?.ForgetSymbolWantedProject(identity);
            }
        }

        else
        {
            current.RemoveAll(
                item => ProductSettings.IsProjectIgnored([item], identity, effectiveDisplay, projectName)
            );
        }

        OnSettingsChanged(_settings with { IgnoredProjects = current });
    }

    /// <summary>
    /// Sizes both pages to the interface text size (#202): the editor's and the Object Browser's.
    /// Asked wherever the settings are adopted and wherever a page is made.
    /// </summary>
    private void ScaleInterface()
    {
        _editorSurface?.Browser?.SetZoomFactor(_settings.UiScale);
        _browserPalette?.Browser?.SetZoomFactor(_settings.UiScale);
    }

    private volatile bool _stopped;
    private HostHangWatchdog? _hostWatchdog;

    public AddInSession(DispatchObject editor, DispatchObject? addIn)
    {
        _editor = editor;
        _addIn = addIn;
        HostActivity.BindHostThread(_hostThreadId);
        Interop.HostApplication.RememberEditor(editor);

        // The inventory reads each bare control's type library through the panel's own reader, so
        // a class is walked once for both. A field initializer cannot say this - it may not name
        // another field - which is the only reason it is here.
        _controlDefaults = new ControlDefaults(_propertyTypes);
    }

    /// <summary>Automation object for the editor itself.</summary>
    public DispatchObject Editor => _editor;

    /// <summary>
    /// Whether a component is the evaluator's scratch module, which briefly exists during every
    /// Immediate evaluation and must never reach a tab, the explorer, the properties panel, or
    /// the editor: it surfacing is what made every evaluation flash the screen.
    /// </summary>
    /// <summary>
    /// True for any ephemeral generated module (`XlideImmediateScratch`, `XlideTestDispatch`,
    /// `XlideRun*`) that should stay invisible to the editor surface, tab strip, Explorer tree,
    /// and component watches (#482).
    /// </summary>
    private static bool IsEphemeralComponent(string? name) => TestRunService.IsEphemeralGeneratedModule(name);

    private static bool IsScratchComponent(string? name) =>
        string.Equals(name, ImmediateEvaluator.ScratchModule, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Walks a project's components, handing each real one to `take` with its name. Two rules,
    /// each stated once because they are correctness properties, not conveniences: the
    /// evaluator's scratch module is skipped - a fixture that counts it counts wrong, and so
    /// does a tree that lists it - and an entry that cannot be read costs that entry alone,
    /// never the walk. The walk was hand-rolled three times (twice behind the xlide api, once
    /// in the publish path) with the filter spelled positively in one and negatively in
    /// another, and the projects route's copy had the containment wrong: its per-component
    /// read sat inside the try wrapping the whole project, so one unreadable component dropped
    /// the entire project from the reply (the audit's B18).
    /// </summary>
    private static void ForEachRealComponent(DispatchObject project, Action<DispatchObject, string> take)
    {
        using var components = project.GetObject("VBComponents");
        var count = components?.GetInt32("Count") ?? 0;

        for (var i = 1; i <= count; i++)
        {
            try
            {
                using var component = components!.GetItem(i);

                if (component?.GetString("Name") is { Length: > 0 } name && !IsEphemeralComponent(name))
                {
                    take(component, name);
                }
            }

            catch (Exception ex)
            {
                Log.Verbose($"components: entry {i} could not be read ({ex.GetType().Name})");
            }
        }
    }

    /// <summary>
    /// Whether the editor is stopped inside the module this product evaluates lines in.
    ///
    /// The one state that is safe to end without asking. A developer stopped at their own
    /// breakpoint is stopped in one of THEIR modules; only this product ever puts code in the
    /// scratch module, so a session stopped there is one nobody is looking at and one that will
    /// otherwise refuse every evaluation that follows.
    /// </summary>
    private bool StoppedInScratchModule()
    {
        try
        {
            using var project = _editor.GetObject("ActiveVBProject");

            if ((project?.GetInt32("Mode") ?? DesignMode) == DesignMode)
            {
                return false;
            }

            using var pane = _editor.GetObject("ActiveCodePane");
            using var code = pane?.GetObject("CodeModule");
            using var component = code?.GetObject("Parent");

            return IsScratchComponent(component?.GetString("Name"));
        }

        catch (Exception ex)
        {
            // Unreadable answers no. A reset that cannot be justified is worse than one skipped.
            Log.Info($"immediate: could not tell where the editor is stopped ({ex.GetType().Name})");
            return false;
        }
    }

    /// <summary>
    /// Whether the editor is stopped inside this product's scratch module, asked from ANY thread.
    ///
    /// Reading the editor is COM, so the question hops to the host thread and comes straight back.
    /// It is deliberately a hop per ask rather than a cached flag: the whole point of asking
    /// repeatedly is that the answer changes underneath, and a cached one would be the reason the
    /// loop never ends.
    /// </summary>
    private bool ScratchBreakStanding()
    {
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            return StoppedInScratchModule();
        }

        if (_editorSurface is not { } surface)
        {
            return false;
        }

        var answered = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

        if (!surface.RunOnHostThread(() =>
            {
                var standing = false;

                try
                {
                    standing = StoppedInScratchModule();
                }

                finally
                {
                    answered.TrySetResult(standing);
                }
            }))
        {
            return false;
        }

        // A host thread that cannot answer in two seconds is busy with something that is not this,
        // and reporting "not stuck" lets the evaluation try and report its own failure honestly.
        return answered.Task.Wait(2000) && answered.Task.Result;
    }

    /// <summary>Takes the scratch module away, which a reset on its own does not.</summary>
    private void RemoveScratchModule()
    {
        try
        {
            using var project = _editor.GetObject("ActiveVBProject");
            using var components = project?.GetObject("VBComponents");

            if (components is null)
            {
                return;
            }

            // By index, the way the evaluator's own clean-up does it: `Item` by name throws when
            // the module is absent, which is the ordinary case and not worth an exception.
            var count = components.GetInt32("Count");

            for (var i = count; i >= 1; i--)
            {
                using var candidate = components.GetItem(i);

                if (IsScratchComponent(candidate?.GetString("Name")) && candidate is not null)
                {
                    using (HoldCodePanes())
                    {
                        components.InvokeWithObject("Remove", candidate);
                    }

                    Log.Info("immediate: the scratch module has been taken away");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"immediate: the scratch module could not be taken away ({ex.GetType().Name})");
        }
    }

    public void Start()
    {
        Log.Info("session starting");
        ReportEnvironment();
        Log.Info("session started");
    }

    /// <summary>Called once the host has finished its own startup and the object model is settled.</summary>
    public void HostStartupComplete()
    {
        // THE ENGINE GOES FIRST, because it is the longest pole in the session by two orders of
        // magnitude and everything else here is microseconds against it.
        //
        // Measured 2026-08-11 on a real ALT+F11: the page is up and usable at 574ms, and the engine
        // is not connected until 3,370ms - so for 2.8 seconds the editor is on screen with no
        // diagnostics, no completions and no hover, which is what "xlide is slow to load" actually
        // describes. The cost is reading a 90 MB Node image off disk while Excel, the VBE and a
        // WebView2 browser process are all starting at once; standalone the same launch is 1.27s
        // cold and 190ms warm.
        //
        // Nothing below depends on it: Start only spawns the process and returns, and the first
        // pass runs from the connect callback seconds later, by which time both calls under this
        // have long finished. So starting it before two COM enumerations rather than after them
        // costs nothing and takes their duration off a wait the developer is sitting through.
        //
        // THE SETTINGS FILE IS READ FIRST (#285). The analysis takes the machine's rule overrides
        // when it is made, and this used to run while the record was still the defaults: the
        // file was read only when the editor surface came up, and nothing handed its overrides
        // on, so a rule turned off in an earlier session went on being reported until the
        // developer changed some override in this one. A file read is microseconds.
        _settings = LoadSettings();
        StartAnalysis();

        ReportOpenProjects();
        TrackCodePanes();

        // An editor with no panes at all never fires the pane events the surface normally
        // arrives on, and a developer opening a fresh workbook's editor would meet the native
        // gray shell. The surface goes up now, showing the empty workspace and the explorer.
        TryShowEmptyWorkspace();

        // The local door: state, windows, commands by name. Shipped in every build and OPENED in
        // none of them unless someone said so - see ApiWanted for which way each build leans.
        //
        // The lean is LOGGED, and said as one of two whole phrases rather than an interpolated
        // word, because `ApiOpenUnlessTold` is a const: the compiler folds the ternary and only
        // the taken phrase survives into the binary. So `verify.ps1` can read a published shim
        // and prove which way it leans, instead of trusting that the `#if` was written the right
        // way round - which is the one thing about this change worth proving mechanically.
        Log.Info(
            ApiOpenUnlessTold
                ? "xlide api: this build opens the door unless told otherwise"
                : "xlide api: this build keeps the door shut unless told otherwise"
        );

        OpenOrCloseApi(ApiWanted(_settings));

        // Zero-COM Release/Debug watchdog so any future host UI-thread stall logs the active
        // phase, marshal queue health, foreground window, and standing dialogs instead of going
        // silent (#580).
        _hostWatchdog ??= HostHangWatchdog.Start(
            () => _frame,
            () => _editorSurface?.MarshalQueueState() ?? (0, -1, -1),
            () => _lastPublishedMode,
            () => _editorSurface?.Module
        );
    }

    /// <summary>
    /// Which way this build leans when the settings file has not said.
    ///
    /// THE ONE PLACE THE TWO BUILDS DIFFER, and it is a named constant rather than a bare `#if`
    /// around the expression so that it reads as a value and cannot be flattened by accident: a
    /// pass over this file that strips DEBUG directives and keeps the DEBUG branch turns a bare
    /// conditional into `true` and ships the door open, which is exactly the failure this whole
    /// change exists to prevent. It happened, to me, within a minute of writing it (2026-08-22).
    /// `verify.ps1` asserts the shipped default rather than trusting this line.
    /// </summary>
    private const bool ApiOpenUnlessTold =
#if DEBUG
        true;
#else
        false;
#endif
    /// <summary>
    /// Whether the api door should be listening, from the setting and this build's own lean.
    ///
    /// A dev build leans OPEN because the harness is the reason it exists; a shipped build leans
    /// SHUT because a door nobody asked for should not be listening. An explicit true or false in
    /// the settings file outranks the lean in both.
    /// </summary>
    private static bool ApiWanted(ProductSettings settings) => settings.ApiEnabled ?? ApiOpenUnlessTold;

    /// <summary>
    /// Opens the api door, or shuts it. Idempotent, and safe to call before the session is up.
    ///
    /// BOTH DOORS MOVE TOGETHER. The HTTP door and the in-process one (GetObject(, "Xlide.Api"))
    /// are one capability wearing two coats - the same routes, the same authority over the same
    /// project - so a switch that moved only one of them would be a switch that lies.
    /// </summary>
    private void OpenOrCloseApi(bool open)
    {
        var isOpen = _apiServer is not null || _insideDoorRef is not null || _insideDoorRotTicket != 0;

        if (open == isOpen)
        {
            return;
        }

        if (open)
        {
            _apiServer = ApiServer.Start(AnswerApiRequest);

            if (_apiServer is not null)
            {
                OfferInsideDoor();
            }

            return;
        }

        RetireInsideDoor();
        _apiServer?.Dispose();
        _apiServer = null;
        Log.Info("xlide api: the door is shut");
    }

    /// <summary>
    /// Creates the surface over a frame if it is not already there, and wires it. A frame change
    /// means a new surface rather than a move: the surface belongs to one parent.
    /// </summary>
    [System.Diagnostics.CodeAnalysis.MemberNotNullWhen(true, nameof(_editorSurface))]
    private bool EnsureSurfaceForFrame(nint host)
    {
        if (_editorSurface is not null && _editorSurface.Host != host)
        {
            Log.Info("editor surface: the document area changed, rebuilding");
            _editorSurface.Dispose();
            _editorSurface = null;

            _frameSubclass?.Dispose();
            _frameSubclass = null;

            _nativeKeyGuardHook?.Dispose();
            _nativeKeyGuardHook = null;

            _ghostReaders?.Dispose();
            _ghostReaders = null;
        }

        if (_editorSurface is not null)
        {
            return true;
        }

        _editorSurface = EditorSurface.Create(host, default);

        if (_editorSurface is null)
        {
            return false;
        }

        // In the frame's message chain, so a resize re-places the surface synchronously -
        // before the native layout paints - instead of a posted event later. The event route
        // stays as the correcting pass.
        _framePreferences = new WindowPreferences(UserPreferences, "editorWindow");
        _frameSubclass ??= FrameSubclass.Install(
            host,
            PlaceSurfaceFast,
            () => _framePreferences?.Capture(host),
            ScheduleReclaimStolenFocus
        );

        _nativeKeyGuardHook ??= NativeKeyGuardHook.Install(OnCoveredNativeKeyDown);
        _editorSurface.FocusReclaimRetryDue = ReclaimStolenFocusIfNeeded;

        _editorSurface.KeyPressed = OnSurfaceKey;
        // The page asked for a module that is gone: say so on the surface rather than leaving the
        // developer looking at the module they were already on, wondering whether the click landed.
        _editorSurface.ModuleRequested = (component, project, face) =>
        {
            CancelPendingSaveAsCloseIfUnsaved();

            // A designer tab is this product's own state, not a mirror of a native pane: the
            // native designer window stays down (the Toolbox trap), so activating one changes
            // nothing in the object model and everything in the published strip.
            if (face == "design")
            {
                OpenDesignerTab(component, project);
                return;
            }

            // A past-version tab is the same kind of thing: the session's own state, listed by
            // the host so the strip and the api agree, with nothing underneath in the object model.
            if (IsHistoryFace(face))
            {
                ActivateHistoryTab(component, project, face);
                return;
            }

            if (IsPowerQueryFace(face))
            {
                ActivatePowerQueryTab(component, project);
                return;
            }

            // The developer asked for the CODE tab, which must take the active slot back even
            // when the native pane underneath was already this module and nothing else moves.
            _activeDesignerTab = null;
            _activeHistoryTab = null;
            _activePqTab = null;

            /*
             * WITH THE EDITOR'S WINDOW CLOSED, THIS IS NOT THE DEVELOPER ASKING (#190).
             *
             * Nobody can click a tab on a page that is not on screen, so a request that arrives
             * then is the page keeping its own strip in order: a tab list went out that named no
             * active module it holds text for, and it asked for one. That happens whenever the
             * list changes behind a closed editor - and saving the file under a new name
             * renames every tab in it. Showing a native pane is what brings the editor's window
             * back, so a Save As in Excel reopened an editor the developer had closed, a second
             * after the save (the Immediate panel keeps the poll that publishes the list alive).
             *
             * The page still gets its text; the native editor is left exactly as it was closed.
             */
            var windowClosed = _frame != 0 && !Win32.IsWindowVisible(_frame);

            if (windowClosed)
            {
                Log.Info(
                    $"modules: {component} was asked for with the editor's window closed; "
                        + "the surface takes it and the native pane is left alone"
                );
            }

            if (ShowModule(component, project, native: !windowClosed) is { } missing)
            {
                _editorSurface?.Notify(missing);
            }
        };
        // The page's own navigation shows its failure on screen, so it discards the complaint the
        // door reads. (A method group cannot bind here now that GoTo answers one.)
        _editorSurface.NavigateRequested = (component, line, column, project, endColumn) => GoTo(
            component,
            line,
            column,
            project,
            endColumn
        );
        // Defer toolbar/command execution off WebView2's WebMessageReceived callback so modal VBE
        // dialogs and nested message loops cannot deadlock WebView2 (#580).
        _editorSurface.CommandRequested = (name, project) => _editorSurface?.RunOnHostThread(
            () => RunCommand(name, project)
        );
        // The document names its workbook by display name; the write path resolves that to the
        // project identity so a same-named module in another workbook is never the one written.
        //
        // A REFUSED WRITE IS SAID OUT LOUD HERE. This is the developer's own typing on its way to
        // the module, and a write the editor will not take means the text on screen is not the text
        // that will run, compile or save. Silence let them go on typing into a surface that had
        // stopped being the truth.
        _editorSurface.TextChanged = (component, project, text) =>
        {
            _hostCaretFollow.CancelFollow();
            _pendingIdleNativeCaretSyncAtMs = 0;
            CancelPendingSaveAsCloseIfUnsaved();
            var refused = WriteModule(component, text, ProjectIdFromDisplay(project));
            var key = WrittenKey(component, project);

            if (refused is null)
            {
                _saidAboutWrite.Remove(key);
                return;
            }

            _editorSurface?.MarkDeferredBreak(component, project);

            // Never pop ConfirmBreakEdit on background timer/tab flushes (#607): edits stay safely
            // deferred in XLIDE until the developer explicitly runs, steps, compiles, saves, or resets.
            if (refused.StartsWith($"{component} was not written while stopped:", StringComparison.Ordinal))
            {
                _saidAboutWrite[key] = refused;
                return;
            }

            if (_saidAboutWrite.TryGetValue(key, out var already) && already == refused)
            {
                return;
            }

            _saidAboutWrite[key] = refused;
            _editorSurface?.Notify(refused);
        };
        _editorSurface.BreakpointToggleRequested = ToggleBreakpoint;
        _editorSurface.CommitsOnLineLeave = (_, project) => DocumentAutoSaveOn(project);
        _editorSurface.DefersWriteInBreakMode = () => _inBreak;
        _editorSurface.IsHostInBreakMode = () => _inBreak || EffectiveProjectMode() == BreakMode;
        _editorSurface.DeferredEditStateChanged = () => _editorSurface?.RunOnHostThread(() =>
        {
            CancelPendingSaveAsCloseIfUnsaved();
            PublishModules();

            if (_inBreak)
            {
                UpdateDebugState();
            }
        });
        _editorSurface.AdoptedTextSynced = (
            module,
            project,
            previousText,
            adoptedText
        ) => _editorSurface?.RunOnHostThread(() =>
        {
            if (project is { Length: > 0 } && _savedBaselines.TryGetValue(BaselineKey(project, module), out var savedBaseline) && string.Equals(savedBaseline, previousText, StringComparison.Ordinal))
            {
                _savedBaselines[BaselineKey(project, module)] = adoptedText;
            }

            PublishModules();
        });
        _editorSurface.SearchRequested = OnSearchRequested;
        _editorSurface.ReplaceAllRequested = OnReplaceAllRequested;
        _editorSurface.ReplaceMatchRequested = OnReplaceMatchRequested;
        _editorSurface.Polled = PollDebugState;
        _editorSurface.PlacementSettled = () =>
        {
            RefreshSurfacePlacement();

            // AND THE TEXT, once the events have paused. The host can write into the module
            // already showing and then point at it, which changes nothing about which pane is
            // active, so the pane follow never reads a module. Access does it for every event
            // chosen in a form's property sheet or right-click Build Event: it adds the handler
            // to the form's module and brings the editor forward (#254, #686). The bounded follow
            // window armed by CameForward covers both this settle pass and slower multi-button
            // forms that finish moving VBE7's caret after 150ms.
            var followHostCaret = _hostCaretFollow.IsFollowing(Environment.TickCount64);
            ResyncFromModule(followHostCaret);

            if (followHostCaret)
            {
                InvalidateWorkbookSavedCache();
                PublishModules();
            }
        };
        _editorSurface.EvaluateRequested = EvaluateFromPanel;
        _editorSurface.SetLocalValueRequested = SetLocalValueFromPanel;
        _editorSurface.BreakEditApplyRequested = (
            followUp,
            closeModule,
            closeProject
        ) => _editorSurface?.RunOnHostThread(() => ApplyBreakEditResetAndFollowUp(followUp, closeModule, closeProject));
        _editorSurface.BreakEditReviewRequested = () => _editorSurface?.RunOnHostThread(ReviewPendingBreakEdit);
        _editorSurface.ExternalOpenRequested = url => _editorSurface?.RunOnHostThread(() => OpenExternal(url));
        _editorSurface.UpdateActionRequested = action => _editorSurface?.RunOnHostThread(() =>
        {
            if (OnUpdateAction(action) is { } refused)
            {
                _editorSurface?.Notify(refused);
                ShowUpdate(open: false);
            }
        });
        _editorSurface.RenameUndoRequested = id => _editorSurface?.RunOnHostThread(() => UndoRename(id));
        _editorSurface.DocumentRequested = PublishDocument;
        _editorSurface.FormMarkupRequested = PublishFormMarkup;
        _editorSurface.FormMarkupApplyRequested = ApplyFormMarkup;
        _editorSurface.DesignerEventStubRequested = OnDesignerEventStub;
        _editorSurface.DesignerZOrderRequested = OnDesignerZOrder;
        _editorSurface.TestsActionRequested = (action, target, file, tags, outcomes) => _editorSurface?.RunOnHostThread(
            () => OnTestsAction(action, target, file, tags, outcomes)
        );
        _editorSurface.TagsRequested = refresh => _editorSurface?.RunOnHostThread(() => PublishTags(refresh));

        // "Size to Fit" on the canvas. The measurement is the host's because MSForms' AutoSize is
        // the only thing that knows what a control's natural size is - see MeasureAutoSize - and
        // the ANSWER goes back to the page, which writes it into the document. So the form is
        // touched to measure and never to change: the size reaches it at Ctrl+S like every other
        // gesture, and a Ctrl+Z before that leaves nothing behind.
        _editorSurface.DesignerAutoSizeRequested = (id, module, project, control) => _editorSurface?.RunOnHostThread(
            () =>
            {
                using var component = FindComponent(module, ProjectIdFromDisplay(project), out _);

                if (component is null)
                {
                    _editorSurface?.ShowDesignerAutoSize(id, null, null);
                    return;
                }

                var (width, height, refused) = FormDesignService.MeasureAutoSize(component, module, control);

                if (refused is not null)
                {
                    Log.Info($"designer: autosize for {module}.{control} answered nothing ({refused})");
                }

                _editorSurface?.ShowDesignerAutoSize(id, width, height);
            }
        );
        _editorSurface.DesignerSetPropertyRequested = OnDesignerSetProperty;
        _editorSurface.DesignerSelectionRequested = (module, project, control) => _editorSurface?.RunOnHostThread(
            () =>
            {
                // The canvas said what it selected; the panel follows. An empty control is
                // the form's ground - the component itself, the row set that always existed.
                _propertiesTarget = module;
                _propertiesProject = ProjectIdFromDisplay(project);
                _propertiesControl = string.IsNullOrEmpty(control) ? null : control;
                PublishProperties();
            }
        );
        // Pure text both ways: the lint is Core's tolerant parse, no designer is touched,
        // and the answer goes straight back - the one language, saying early what the
        // apply would say late.
        _editorSurface.FormMarkupLintRequested = (module, project, markup) =>
        {
            // The tolerant pass collects the squiggles; the strict parse - the ONE grammar,
            // the apply's own - yields the draft the canvas previews as the developer types.
            // A text the apply would refuse has no draft, and the canvas holds its last
            // picture rather than blanking under a half-typed line.
            Core.Forms.FormSpec? draft = null;

            try
            {
                draft = Core.Forms.FormMarkup.Parse(markup);
            }

            catch (Core.Forms.FormMarkupException)
            {
                // The findings already carry the refusal, line and all.
            }

            _editorSurface?.PublishFormMarkupLint(module, project, Core.Forms.FormMarkup.Lint(markup), draft);
        };
        _editorSurface.FormMarkupVocabularyRequested = (module, project) => _editorSurface?.RunOnHostThread(
            () => PublishFormMarkupVocabulary(module, project)
        );
        _editorSurface.PanelChanged = OnPanelChanged;
        _editorSurface.MenuRequested = OnMenuRequested;
        // Defer menu execution, property edits, component mutations, tab close, and host actions
        // off WebView2's WebMessageReceived callback so synchronous VBE dialogs, VBComponents.Remove
        // message pumps, and third-party add-in modals (such as Rubberduck Settings/About) cannot
        // deadlock WebView2 (#580).
        _editorSurface.MenuExecuteRequested = path => _editorSurface?.RunOnHostThread(
            () => OnMenuExecuteRequested(path)
        );
        _editorSurface.PropertyEditRequested = (component, name, value) =>
        {
            var capturedTarget = _propertiesTarget;
            var capturedProject = _propertiesProject;
            var capturedControl = _propertiesControl;
            _editorSurface?.RunOnHostThread(
                () => OnPropertyEdit(component, name, value, capturedTarget, capturedProject, capturedControl)
            );
        };
        _editorSurface.PicturePickRequested = (component, property) =>
        {
            var capturedTarget = _propertiesTarget;
            var capturedProject = _propertiesProject;
            var capturedControl = _propertiesControl;
            OnPicturePick(component, property, capturedTarget, capturedProject, capturedControl);
        };
        _editorSurface.ComponentSelected = OnComponentSelected;
        // The tab's X does not read the outcome: it sees its tab go, or sees the question. The
        // xlide api's caller has neither, so the method answers and this discards.
        _editorSurface.ModuleCloseRequested = (component, project, action, face) => _editorSurface?.RunOnHostThread(
            () =>
            {
                // A designer tab's unapplied edits live in the PAGE, so nothing here can know to
                // hold the close - and the page asks its own question before sending one, which it
                // did not until 2026-08-16 (this comment claimed it did; the hunt found the claim
                // false and a Ctrl+W losing three moves with nothing said). By the time a close for
                // a designer tab arrives here it has been answered, so it is unconditional.
                if (face == "design")
                {
                    CloseDesignerTab(component, project);
                    return;
                }

                // A past-version tab is read-only, so its close has no question to ask either.
                if (IsHistoryFace(face))
                {
                    CloseHistoryTab(component, project, face);
                    return;
                }

                if (IsPowerQueryFace(face))
                {
                    ClosePowerQueryTab(component, project);
                    return;
                }

                OnModuleCloseRequested(component, project, action);
            }
        );
        _editorSurface.ComponentInsertRequested = (kind, project) => _editorSurface?.RunOnHostThread(
            () => InsertComponent(kind, project)
        );
        _editorSurface.HostActionRequested = (command, arguments) => _editorSurface?.RunOnHostThread(
            () => OnHostActionRequested(command, arguments)
        );
        _editorSurface.ComponentRemoveRequested = (component, project, exportFirst) => _editorSurface?.RunOnHostThread(
            () =>
            {
                if (exportFirst)
                {
                    ExportAndRemoveComponent(component, project);
                    return;
                }

                if (RemoveComponent(component, project) is { } refused)
                {
                    _editorSurface?.Notify(refused);
                }
            }
        );
        _editorSurface.ComponentExportRequested = (component, project) => _editorSurface?.RunOnHostThread(
            () => ExportComponent(component, project)
        );
        _editorSurface.ComponentDragExportRequested = (
            component,
            project,
            asText,
            line,
            member
        ) => _editorSurface?.RunOnHostThread(
            () => StartComponentExternalDrag(component, project, asText, line, member)
        );
        _editorSurface.ComponentCopyToProjectRequested = (
            component,
            sourceProject,
            targetProject
        ) => _editorSurface?.RunOnHostThread(() => CopyComponentToProject(component, sourceProject, targetProject));
        _editorSurface.ReferenceMapRequested = (requestId, project) => _editorSurface?.RunOnHostThread(
            () => OnReferenceMapRequested(requestId, project)
        );
        _editorSurface.SaveReferenceMapRequested = (project, ext, content) => _editorSurface?.RunOnHostThread(
            () => OnSaveReferenceMapRequested(project, ext, content)
        );
        _editorSurface.ProjectDragReferenceMapRequested = (project) => _editorSurface?.RunOnHostThread(
            () => StartProjectReferenceMapDrag(project)
        );
        _editorSurface.CompletionRequested = OnCompletionRequested;
        _editorSurface.ImmediateQuestionAsked = OnImmediateQuestion;
        _editorSurface.SurfaceFocused = OnSurfaceFocused;
        _editorSurface.CodeObjectsRequested = OnCodeObjectsRequested;
        _editorSurface.EventHandlerRequested = OnEventHandlerRequested;
        _editorSurface.HoverRequested = OnHoverRequested;
        _editorSurface.SignatureHelpRequested = OnSignatureHelpRequested;
        _editorSurface.SmartEnterRequested = OnSmartEnterRequested;
        _editorSurface.CanonicalCaseRequested = OnCanonicalCaseRequested;
        _editorSurface.LoopSyncRequested = OnLoopSyncRequested;
        _editorSurface.CodeActionsRequested = OnCodeActionsRequested;
        _editorSurface.RefactoringsRequested = OnRefactoringsRequested;
        _editorSurface.AnalysisRulesRequested = OnAnalysisRulesRequested;
        _editorSurface.SuppressFindingRequested = OnSuppressFindingRequested;
        _editorSurface.RuleSeverityChangeRequested = (code, severity) =>
            _ = Task.Run(
                async () =>
                {
                    // Fetch the catalog off the host thread, then hop onto the host thread to apply
                    // the setting (which calls WebView2 zoom and message APIs) and display the notice.
                    var catalog = await AnalysisRuleCatalogAsync().ConfigureAwait(false);
                    var surface = _editorSurface;
                    surface?.RunOnHostThread(() =>
                    {
                        var said = ApplyRuleSeverity(catalog, code, severity);
                        surface.Notify(said);
                    });
                }
            );
        _editorSurface.NavigationRequested = OnNavigationRequested;
        _editorSurface.ReferenceCountRequested = OnReferenceCountRequested;
        _editorSurface.RenameRequested = OnRenameRequested;
        _editorSurface.ModuleRenameRequested = OnModuleRenameRequested;
        _editorSurface.ExtractMethodRequested = OnExtractMethodRequested;
        _editorSurface.ImplementInterfaceRequested = OnImplementInterfaceRequested;
        _editorSurface.EncapsulateFieldRequested = OnEncapsulateFieldRequested;
        _editorSurface.ExtractVariableRequested = OnExtractVariableRequested;
        _editorSurface.InlineVariableRequested = OnInlineVariableRequested;
        _editorSurface.MoveToModuleRequested = OnMoveToModuleRequested;
        _editorSurface.IntroduceParameterRequested = OnIntroduceParameterRequested;
        _editorSurface.OutlineRequested = OnOutlineRequested;
        _editorSurface.CallStackFrameSelected = OnCallStackFrameSelected;
        _editorSurface.SyncRequested = OnSyncRequested;
        _editorSurface.ChangesRequested = OnChangesRequested;
        _editorSurface.ScmRequested = OnScmRequested;
        _editorSurface.PowerQueryRequested = OnPowerQueryRequested;
        _editorSurface.PowerQueryModalStateChanged = open => _pqModalOpen = open;
        _editorSurface.PowerQueryDirtyStateChanged = dirty => _pqHasDirtyDrafts = dirty;
        _editorSurface.ApiRequested = OnApiRequested;
        _editorSurface.SemanticTokensRequested = OnSemanticTokensRequested;
        _editorSurface.LiveAnalysisDue = OnLiveAnalysisDue;
        _editorSurface.LiveTextPushed = (module, project, full, edits, length) => _analysis?.NotifyLiveText(
            module,
            full,
            edits,
            projectId: ProjectIdFromDisplay(project),
            length: length
        );

        // The active-line hold: typing on a line hides the verdicts about it, and the caret
        // settling anywhere else brings them back. Both handlers run on the host thread, and
        // both republish only when the hold actually changed - a keystroke on an already-held
        // line and a caret resting where it was cost nothing. When it did change, the markers
        // that can differ belong to the module released and the module now held, so only those
        // are re-sent; the previously held name is read before the mutation because that is the
        // one Begin overwrites and Release erases.
        _editorSurface.LineTyped = line =>
        {
            var previouslyHeld = _activeLineHold.Module;

            if (
                _editorSurface?.Module is { } typedModule
                && _activeLineHold.Begin(typedModule, line, _editorSurface.Project)
            )
            {
                PublishMarkersToSurface(previouslyHeld, typedModule);
                PublishFindingsToSurface();
            }
        };
        _editorSurface.CaretLineSettled = line =>
        {
            var previouslyHeld = _activeLineHold.Module;

            if (_activeLineHold.Release(_editorSurface?.Module, line, _editorSurface?.Project))
            {
                PublishMarkersToSurface(previouslyHeld);
                PublishFindingsToSurface();
            }

            var nowTick = Environment.TickCount64;

            // Ignore the selection echo immediately following a host-initiated Select() so we do
            // not prematurely cancel the follow window or bounce the caret back to VBE7.
            if (nowTick - _lastHostCaretSentTickMs > 300)
            {
                if (_hostCaretFollow.IsFollowing(nowTick))
                {
                    _hostCaretFollow.CancelFollow();
                }

                if (!_inBreak && !_nativeVbeMode && _frame != 0 && Win32.GetForegroundWindow() == _frame)
                {
                    _pendingIdleNativeCaretSyncAtMs = nowTick + IdleNativeCaretSyncDelayMs;
                    UpdatePolling();
                }
            }
        };

        // The moment the page is up is the moment the menu bar can be covered, and it is not a
        // window event, so nothing else would recompute the bounds. The settings ride the same
        // moment: the page's typing behaviour starts from what the developer chose last time.
        _settings = LoadSettings();
        // Read again here, so a hand edit to the file since the session began is what the page
        // and the analysis both go on with (#285): the analysis holds its own copy of the
        // overrides, and a record replaced without telling it is how the two came apart.
        _analysis?.UseSeverityOverrides(_settings.AnalysisRuleSeverityOverrides);
        _analysis?.UseIgnoredProjects(_settings.IgnoredProjects);
        _analysis?.UseLocale(_settings.EffectiveLanguage);
        ScaleInterface();
        _editorSurface.SettingsChangeRequested = OnSettingsChanged;
        _editorSurface.ResetAllSettingsRequested = OnResetAllSettings;
        _editorSurface.UiStateChangeRequested = SaveUiState;
        _editorSurface.HotkeyRecordingChanged = active => _hotkeyRecording = active;
        _editorSurface.ThemeShown = OnPageThemeShown;
        _editorSurface.Ready = () =>
        {
            _framePreferences?.Restore(host);
            RefreshSurfacePlacement();
            _editorSurface?.ShowSettings(_settings, DetectHostUiLanguage(), SuppressLanguageWelcome());
            _editorSurface?.ShowUiState(LoadUiState(), preferShared: !_uiStatePresented);
            _uiStatePresented = true;

            // A ready can be a RELOADED page, not only the first boot. The surface just
            // re-opened every live document from its own table; everything else the page
            // draws is re-said here, because the first boot got it from the held-message
            // replay and a second ready has nothing held (found live 2026-08-06: a reload
            // came back with models and no tabs, and later without its properties pane).
            //
            // The what-was-last-sent caches reset FIRST: they exist to spare a page that
            // already has the picture, and a page that just booted has nothing. Without
            // this, PublishModules compared against the pre-reload list, matched, and sent
            // nothing - the tabs stayed gone (the tap showed every republish EXCEPT
            // setModules, 2026-08-06).
            _lastModulesKey = null;
            _lastLanguageFactsKey = null;
            _lastPublishedSeedEdition = _analysis?.SeedEdition ?? 0;
            _lastPublishedDebugStatus = default;
            _lastLocalsKey = null;
            _lastWatchesKey = null;
            _lastCallStackStopKey = null;

            lock (_tagsSeen)
            {
                _lastTagsFingerprint = null;
            }

            _editorSurface?.ShowInstallPath(Interop.ShimModule.SharedDirectory);
            _editorSurface?.ShowSystemColours();

            // The newest release, asked for once per session a few seconds from now; and the
            // updater's state re-said to a reloaded page, so a download in flight keeps its dialog.
            ScheduleUpdateCheck();
            ShowUpdate(open: false);
            _hostChrome ??= HostChrome.Install(CodePaneTracker.MainWindow(), Interop.ShimModule.SharedDirectory);
            PublishModules();
            PublishProjects();
            PublishFindingsToSurface();
            PublishMarkersToSurface();
            PublishBreakpoints();
            PublishProperties();
            PublishCachedTags();
            UpdateDebugState();
            ScheduleReclaimStolenFocus();

            // SAY THAT THE LANGUAGE IS STILL COMING. The surface is usable about 2.8 seconds
            // before the engine answers anything (lesson 64), and an editor that looks finished
            // and returns no completions reads as broken. Only when it is genuinely not up yet:
            // a reload of the page mid-session finds the engine already running and says nothing.
            PublishAnalysisStatus();

            if (_analysis is { EngineState: AnalysisEngineState.Starting or AnalysisEngineState.Restarting })
            {
                _editorSurface?.Hold(
                    "Starting analysis. Problems, completions and hover will " + "arrive in a moment."
                );
            }

            else if (_analysis is { EngineIsUp: true, HasCompletedPass: false })
            {
                // If VBE initialized before the editor surface existed (for example with another
                // startup add-in), generation 1 abandoned before it could marshal onto the host
                // thread; trigger the initial pass now that the surface is ready (#567).
                _analysis.Reanalyse();
            }

            InstallConsoleRing();
        };

        // While the loader shows, placement is re-asserted on its heartbeat: the editor is still
        // arranging itself - restoring its size, raising its own bands - and with no pane open
        // there is no window event to notice any of it. Without this, the loader keeps covering
        // the window as it was at the first placement, and a band of native chrome outlives it.
        _editorSurface.LoadingPulse = RefreshSurfacePlacement;

        // THE LOADER GOES UP BEFORE THE SLOW PART, which is everything below this line.
        //
        // The surface exists by now and its overlay knows how to paint the loading screen, but
        // nothing had put it on screen yet: placement was first asked for much later, from the
        // empty-workspace path or from the first pane event. Between here and there the host
        // thread does the work that costs the visible half-second - hiding the editor's own
        // windows, floating and ghosting both debug palettes, starting their reader - and it does
        // all of it without returning to the message loop. So the developer pressed ALT+F11 and
        // watched the editor's frozen native chrome, which reads as the host having hung.
        //
        // Placed and painted here instead, so that time is spent looking at xlide starting.
        // Placement is re-asserted constantly afterwards - the loader's own pulse, the frame
        // subclass, every pane event - so a first placement made a moment before the windows
        // below move is corrected within a tick rather than being load-bearing.
        RefreshSurfacePlacement();

        // Now rather than at start-up. The editor answers that these windows are visible before
        // it has created them, so hiding one then closes something with no window behind it and
        // there is nothing to identify afterwards.
        //
        // And what is about to be hidden is written down first, so a session that stops can
        // put the editor's own arrangement back (#191).
        RememberNativeLayout();
        HideReplacedWindows();
        HideNativeToolbars();
        PrepareLocalsGhost();
        PrepareWatchGhost();

        // Both ghosts are read from one dedicated thread; the host thread only asks and looks.
        // Reading from here re-enters the editor's own accessibility provider and dies in
        // native faults - GhostReaderThread carries the story.
        _ghostReaders = GhostReaderThread.Start(_localsPalette, _watchPalette, NotifyGhostReadingUpdated);

        DressTitleBar(host, FramesLight(), _pageGround);
        _hostChrome ??= HostChrome.Install(host, Interop.ShimModule.SharedDirectory);

        return true;
    }

    /// <summary>True while the surface is up over an editor that has no panes anywhere.</summary>
    private bool _watchingEmpty;

    /// <summary>
    /// Whether the editor's own window is on screen, as placement last saw it. Defaults true so a
    /// session that has not placed anything yet behaves as it always did.
    ///
    /// The polling tiers consult it: an editor whose window has been closed needs nothing watched,
    /// and `_watchingEmpty` alone does not notice, because it is a fact about the workspace and
    /// survives the window that was showing it.
    /// </summary>
    private bool _frameVisible = true;

    /// <summary>The language facts last pushed to the page, so unchanged ones are not re-sent.</summary>
    private string? _lastLanguageFactsKey;

    /// <summary>When the full pass last ran, and whether one is owed from a skipped turn.</summary>
    private long _lastFullAnalysis;
    private bool _fullAnalysisDeferred;
    private const long FullAnalysisQuietMilliseconds = 3000;

    /// <summary>Which panes existed and showed when they were last logged. See TrackCodePanes.</summary>
    private string? _lastPaneComposition;

    /// <summary>In the frame's message chain while the surface lives. See EnsureSurfaceForFrame.</summary>
    private FrameSubclass? _frameSubclass;

    /// <summary>Guards covered native windows against stolen keystrokes during focus-reclaim races (#687).</summary>
    private NativeKeyGuardHook? _nativeKeyGuardHook;

    /// <summary>
    /// Leaves the empty workspace when the object model says modules are open after all.
    ///
    /// The empty view and the tab strip answer to different authorities: the strip is the
    /// object model's open list, while the shown document waits for the PANE TRACKER to
    /// follow a pane. The tracker only ever holds the pane windows it can match by caption
    /// (lesson 28), and when it can match none - every pass "saw 0" while CodePanes held two
    /// - nothing ever showed a module, so the surface drew tabs above its own "No module is
    /// open" (the developer, 2026-08-06). The object model is the authority on whether
    /// anything is open at all, so the empty view defers to it: the active pane's module goes
    /// up, and the workspace stops calling itself empty.
    /// </summary>
    private void AdoptOpenModuleIfEmpty()
    {
        if (!_watchingEmpty || _editorSurface is null || _editorSurface.Module is not null)
        {
            return;
        }

        if (ReadOpenModules() is not { Count: > 0 } open)
        {
            return;
        }

        // The active pane names the module the developer would expect to be looking at; with
        // no active pane the first open one is as good an answer as the editor has.
        var component = ActiveComponentName() ?? open[0].Name;

        // ReadOpenModules carries the workbook by the DISPLAY name the tab strip shows, and
        // everything downstream of here addresses projects by ID. Handing the display name
        // straight on found no component and returned in silence, leaving the very empty view
        // this method exists to clear (2026-08-06).
        var display = open.FirstOrDefault(
            entry => string.Equals(entry.Name, component, StringComparison.OrdinalIgnoreCase)
        ).Project;
        var project = ProjectIdFromDisplay(display) ?? ActivePaneOwner(component);

        Log.Info($"editor surface: {open.Count} module(s) are open after all, showing {component}");

        _watchingEmpty = false;
        ShowModuleInSurface(component, project);
        PublishModules();
        UpdatePolling();
    }

    /// <summary>The active code pane's component name, or null when there is no active pane.</summary>
    private string? ActiveComponentName()
    {
        try
        {
            using var active = _editor.GetObject("ActiveCodePane");
            using var module = active?.GetObject("CodeModule");
            using var component = module?.GetObject("Parent");
            return component?.GetString("Name");
        }

        catch (Exception ex)
        {
            Log.Verbose($"editor surface: no active pane to adopt ({ex.GetType().Name})");
            return null;
        }
    }

    private void TryShowEmptyWorkspace()
    {
        if (_editorSurface is not null || _stopped)
        {
            return;
        }

        var frame = CodePaneTracker.FindFrame();

        if (frame == 0)
        {
            return;
        }

        var documentArea = Win32.FindWindowEx(frame, 0, "MDIClient", null);

        if (documentArea == 0)
        {
            return;
        }

        _frame = frame;
        _documentArea = documentArea;

        if (!EnsureSurfaceForFrame(frame))
        {
            return;
        }

        _surfaceShown = true;
        _watchingEmpty = true;
        _editorSurface!.Clear();
        _editorSurface.ShowModules([], [], null, null);
        PublishProjects();
        RefreshSurfacePlacement();
        UpdatePolling();

        Log.Info("editor surface: opened onto an editor with no panes");
    }

    /// <summary>
    /// Takes the user to a finding: the native pane is selected and the caret placed on it, and the
    /// surface over that pane scrolls to match.
    ///
    /// The native pane is moved as well as the surface, because it stays the text of record and
    /// what the debugger drives. Leaving it where it was would put the two out of step the first
    /// time the user pressed F8.
    /// </summary>
    /// <returns>
    /// Null when the caret is where it was asked to be, otherwise what stopped it. A navigation
    /// that finds no pane leaves the caret in the module that was already shown, and a caller that
    /// goes on to set a breakpoint or press Run then acts on the wrong module. The developer sees
    /// that happen; a script told nothing does not.
    /// </returns>
    private string? GoTo(string component, int line, int column, string? projectDisplay = null, int? endColumn = null)
    {
        try
        {
            // A NAMED workbook that resolves to nothing is refused here rather than dropped to
            // null, because null means "whichever holds this module" - so a caret or a breakpoint
            // aimed at a misspelt workbook would land in another one that happens to have a module
            // of the same name, which is the case this argument exists to prevent.
            var projectId = ProjectIdFromDisplay(projectDisplay);

            if (projectId is null && projectDisplay is { Length: > 0 })
            {
                Log.Info($"navigate: no workbook answers to '{projectDisplay}'");
                return $"no open workbook answers to '{projectDisplay}'";
            }

            var switchingModule = !string.Equals(_editorSurface?.Module, component, StringComparison.OrdinalIgnoreCase)
                || (projectId is not null
                    && !string.Equals(_shownProject, projectId, StringComparison.OrdinalIgnoreCase));

            if (switchingModule && _editorSurface is not null)
            {
                _deferBreakpointRestoresDuringFlush = true;

                try
                {
                    _editorSurface.FlushEdits();
                }

                finally
                {
                    _deferBreakpointRestoresDuringFlush = false;
                }
            }

            using var pane = FindCodePane(component, projectId);

            if (pane is null)
            {
                Log.Info($"navigate: no pane for {component}");
                return $"no code pane for '{component}'"
                    + (projectDisplay is { Length: > 0 } ? $" in {projectDisplay}" : string.Empty);
            }

            pane.Invoke("Show");

            try
            {
                _editor.SetObject("ActiveCodePane", pane);
            }

            catch (Exception ex)
            {
                Log.Verbose($"navigate: could not set ActiveCodePane for {component} ({ex.GetType().Name})");
            }

            var nativeLine = MapSurfaceLineToNativeIfDeferred(projectId, projectDisplay, component, line);
            var targetEndColumn = endColumn is { } ec && ec > column ? ec : column;
            var (vbeColumn, vbeEndColumn) = ToVbeByteSelection(pane, nativeLine, column, nativeLine, targetEndColumn);
            pane.Invoke("SetSelection", nativeLine, vbeColumn, nativeLine, vbeEndColumn);
            _hostCaretFollow.CancelFollow();
            RecordHostCaretBaselineFromActivePane();

            // The surface shows one (module, WORKBOOK) pair, and a module name is not unique
            // across workbooks: two open workbooks can each hold a Helpers. Comparing the name
            // alone made a navigation to the other workbook's Helpers a no-op on the surface -
            // the native pane moved and the surface stayed where it was, showing a different
            // workbook's module of the same name (2026-08-07). A navigation that names no
            // project keeps the old meaning: whichever one is shown.
            // AND A DESIGNER TAB IS NOT ITS FORM'S CODE. "The shown module" carries a name and a
            // workbook and no FACE, so a form whose designer tab holds the active slot reported
            // that module as already showing: the branch below revealed a line in a document
            // nobody was looking at, and clicking a Sub under a form in the tree did nothing
            // visible at all (the owner, 2026-08-18). The code face has to take the slot first,
            // which is exactly what a click on the code tab does.
            var designerHoldsTheSlot = _activeDesignerTab is not null
                || _activeHistoryTab is not null
                || _activePqTab is not null;

            var alreadyShowing = !designerHoldsTheSlot
                && string.Equals(_editorSurface?.Module, component, StringComparison.OrdinalIgnoreCase)
                && (projectId is null || string.Equals(_shownProject, projectId, StringComparison.OrdinalIgnoreCase));

            if (alreadyShowing)
            {
                _editorSurface!.Reveal(line);
            }

            else if (_editorSurface is not null)
            {
                // TAKING THE SLOT BACK FROM WHICHEVER DESIGNER TAB HELD IT, not only this form's.
                // PublishModules clears this when the NATIVE active pane moves, and here it does
                // not move - the form's code pane was already the active one underneath, which is
                // why the tab never changed. It also decides where F5 and Ctrl+S are aimed, so a
                // navigation that leaves it standing leaves Run pointed at a form the developer
                // has navigated away from: with FormA's tab up, going to Module1 already put the
                // code tab on screen and left Run applying FormA.
                _activeDesignerTab = null;
                _activeHistoryTab = null;
                _activePqTab = null;

                // A navigation can target a module the surface has never shown. The Show
                // above opens it in the object model, but from the empty workspace that
                // open arrives with no window event the tracker can hear, and the surface
                // sat on the empty view while the object model insisted the pane was
                // active (2026-08-05, caught by the semantic probe on its first run). The
                // module goes onto the surface the way the explorer puts one there.
                ShowModuleInSurface(component, projectId);
                PublishModules();
                _editorSurface.Reveal(line);
            }

            // In Break Mode, explicit navigation (Explorer, Search, Go to Definition, Problems)
            // moves VBE's caret without moving the executing statement; record it after any module
            // switch so the yellow marker stays strictly on TrueStop and polls do not fight the caret (#573).
            if (_inBreak)
            {
                var actualPaneLine = nativeLine;

                try
                {
                    Span<int> sel = stackalloc int[4];
                    pane.InvokeInt32s("GetSelection", sel);

                    if (sel[0] >= 1)
                    {
                        actualPaneLine = sel[0];
                    }
                }

                catch
                {
                    // Fall back to mapped nativeLine when selection cannot be read.
                }

                NoteBreakSurfaceNavigation(projectId, component, actualPaneLine);
            }

            // Activating the native pane moved keyboard focus onto it, and the developer is not
            // looking at it. Without this, every key after a navigation went to the covered
            // pane: Ctrl+W closed nothing, typing typed nowhere visible. Also schedule a deferred
            // reclaim turn so any queued VBE7 MDI focus settle cannot strand focus behind (#687).
            _editorSurface?.Focus();
            ScheduleReclaimStolenFocus();

            Log.Info($"navigate: {component}({line},{column})");
            return null;
        }

        catch (Exception ex)
        {
            Log.Error($"navigate: could not go to {component}({line},{column})", ex);
            return $"the navigation to '{component}' raised {ex.GetType().Name}";
        }
    }

    /// <summary>
    /// Brings up the analysis engine and reports what it finds.
    ///
    /// Started, not awaited. The host is still finishing its own start-up at this point and nothing
    /// here is worth delaying that for; findings arrive when they arrive.
    /// </summary>
    private void StartAnalysis()
    {
        try
        {
            _analysis = new AnalysisService(_editor)
            {
                DeferredSourceOverlay = (moduleName, projectDisplay) => _editorSurface?.TryGetPendingDocText(
                    moduleName,
                    projectDisplay,
                    out var pending
                )
                    == true
                    ? pending
                    : null
            };
            _analysis.UseSeverityOverrides(_settings.AnalysisRuleSeverityOverrides);
            _analysis.UseIgnoredProjects(_settings.IgnoredProjects);
            _analysis.UseLocale(_settings.EffectiveLanguage, reanalyse: false);

            // The Tests pane rediscovers whenever a pass finds the text moved, from the very
            // snapshot the pass just read - no read of its own, and silent unless the
            // discovered shape changed.
            _analysis.SnapshotObserved = OnAnalysisSnapshot;

            // And the tree - with the two panes' file lists behind it - follows files opening
            // and closing in the host, which nothing in here would otherwise notice.
            _analysis.ProjectsObserved = OnProjectsObserved;

            // An engine that has dropped its mirror of the module being analysed is sent the
            // surface's text again, on the host thread so it goes in order with the typing (#105).
            _analysis.LiveMirrorMissing = (projectId, module) => _editorSurface?.RunOnHostThread(
                () => _editorSurface?.RepushLiveText(module, DisplayFromProjectId(projectId))
            );

            _analysis.EngineStateChanged = state => _editorSurface?.RunOnHostThread(() =>
            {
                PublishAnalysisStatus(state);

                if (state == AnalysisEngineState.Ready)
                {
                    _editorSurface?.NotifyAnalysisMoved();
                }
            });

            // The engine dying is not a crash: it is a separate process, and the service starts
            // it again a few times (#257). Said either way, because everything else keeps
            // working - the Problems panel reads "0 Errors" whether analysis is running or not.
            _analysis.EngineRestarting = () => _editorSurface?.RunOnHostThread(
                () => _editorSurface?.Notify(
                    "Analysis stopped and is starting again. The problems listed will catch up " + "in a moment."
                )
            );

            // And when initial startup fails (antivirus block, missing binary, or cold-start timeout),
            // clear the "Starting analysis..." hold and inform the user (#567, #576).
            _analysis.EngineStartFailed = detail => _editorSurface?.RunOnHostThread(() =>
            {
                _editorSurface?.Hold(string.Empty);
                var message = detail is { Length: > 0 } ? $"The analysis engine could not start. Problems, references, and definitions are unavailable until it starts. ({detail})" : "The analysis engine could not start. Problems, references, and definitions are unavailable until it starts.";
                _editorSurface?.Notify(message);
            });

            // And when the restarts are spent, which is the end of analysis until retried (#576).
            _analysis.EngineStopped = detail => _editorSurface?.RunOnHostThread(() =>
            {
                var baseMessage = "Analysis has stopped. The problems listed are from the last pass and will not " + "change. Use Retry Analysis in the Problems pane to start it again.";
                var message = detail is { Length: > 0 } ? $"{baseMessage} ({detail})" : baseMessage;
                _editorSurface?.Notify(message);
            });

            // AND THE WAIT BEFORE IT EVER STARTS, which is the one the developer actually meets.
            //
            // Measured on a real ALT+F11 (lesson 64): the surface is up and usable at 574ms and
            // the engine is not connected until 3,370ms. For those 2.8 seconds the editor looks
            // finished and has no diagnostics, no completions and no hover - so a developer types
            // into what appears to be a working editor and gets nothing back, which reads as
            // broken rather than as loading. Nothing can make a 90 MB image load faster here; what
            // it can do is stop pretending.
            //
            // Held rather than timed, because the length of the wait is not known in advance, and
            // taken away by the engine itself rather than by a clock.
            _analysis.EngineReady = () => _editorSurface?.RunOnHostThread(() => _editorSurface?.Hold(string.Empty));

            // The read of the projects belongs to the thread that owns them. The door is the
            // overlay's action timer, and it answers false while there is no surface to carry
            // it - the service retries rather than reading from the wrong thread.
            _analysis.HostMarshal = action => _editorSurface?.RunOnHostThread(action) == true;

            _analysis.LanguageFactsReady += (types, procedures) =>
            {
                // Unchanged words are not sent: the page rebuilds its tokenizer on arrival,
                // which re-tokenizes the whole module, and the lists rarely change.
                var factsKey = string.Join('\n', types) + "\0" + string.Join('\n', procedures);
                var typeCopy = types.ToArray();
                var procCopy = procedures.ToArray();
                _editorSurface?.RunOnHostThread(() =>
                {
                    if (factsKey == _lastLanguageFactsKey)
                    {
                        return;
                    }

                    _lastLanguageFactsKey = factsKey;
                    Log.Info($"analysis: language facts, {typeCopy.Length} type(s), {procCopy.Length} procedure(s)");
                    _editorSurface?.SetLanguageFacts(typeCopy, procCopy);
                });
            };

            _analysis.FindingsReady += findings =>
            {
                var seedEdition = _analysis.SeedEdition;
                Log.Info($"analysis: {findings.Count} finding(s)");

                // The log keeps a bounded record for support. A project with thousands of findings
                // would otherwise write a novel on every pass.
                foreach (var finding in findings.Take(20))
                {
                    Log.Info(
                        $"  {finding.Module}({finding.StartLine},{finding.StartColumn}) "
                            + $"{finding.Severity} {finding.Code}: {finding.Message}"
                    );
                }

                if (findings.Count > 20)
                {
                    Log.Info($"  and {findings.Count - 20} more");
                }

                // This callback arrives on the engine's reader thread, and the browser refuses
                // any other thread than its own. Updating _findings inside RunOnHostThread keeps
                // all reads and writes on the host UI thread.
                _editorSurface?.RunOnHostThread(() =>
                {
                    _findings = findings;
                    PublishMarkersToSurface();
                    PublishFindingsToSurface();

                    if (seedEdition != _lastPublishedSeedEdition)
                    {
                        _editorSurface?.NotifyAnalysisMoved();
                    }

                    _lastPublishedSeedEdition = seedEdition;
                });
            };

            _analysis.Start();
        }

        catch (Exception ex)
        {
            Log.Error("analysis: could not be started", ex);
        }
    }

    /// <summary>
    /// Starts watching where the editor puts its code panes. Nothing is drawn over them yet; this
    /// establishes the map an editor surface will be positioned by, and proves it stays correct
    /// while the user rearranges the editor.
    /// </summary>
    private void TrackCodePanes()
    {
        try
        {
            _codePanes = new CodePaneTracker(_editor);
            _codePanes.Changed += panes =>
            {
                // A drag reports a new rectangle per mouse move, and following it is routine, not
                // an event: logging each wrote hundreds of identical lines in a second. Which
                // panes exist and whether they show is what changes rarely and reads as a story.
                var composition = string.Join(
                    "|",
                    panes.Select(pane => pane.Component + (pane.IsVisible ? string.Empty : "~"))
                );

                if (composition != _lastPaneComposition)
                {
                    _lastPaneComposition = composition;
                    Log.Info($"code panes: {panes.Count} open");

                    foreach (var pane in panes)
                    {
                        Log.Info(
                            $"  {pane.Component} at {pane.Bounds.Left},{pane.Bounds.Top} "
                                + $"{pane.Bounds.Width}x{pane.Bounds.Height}"
                                + (pane.IsVisible ? string.Empty : " (hidden)")
                        );
                    }
                }

                FollowActivePane(panes);
            };

            // While the editor is refusing refreshes, the window events that normally drive them
            // prove nothing. The poll timer becomes the way back: it keeps asking until the
            // editor answers, and the answer is what removes a closed tab from the strip.
            _codePanes.RefreshFailed += () =>
            {
                _pollsRemaining = Math.Max(_pollsRemaining, (int)(20_000 / DebugPollMilliseconds));
                UpdatePolling();
            };

            // The frame resizing is not a pane event. With no visible pane - the empty
            // workspace - nothing else hears it, and the surface sat at its old size while the
            // window grew around it. The frame's own events re-derive placement in every state.
            _codePanes.FrameChanged = OnFrameChanged;
            _codePanes.FocusMoved = OnProcessFocusMoved;
            _codePanes.CameForward = window =>
            {
                if (!_surfaceShown || _nativeVbeMode)
                {
                    return;
                }

                if (window == _frame)
                {
                    _pendingIdleNativeCaretSyncAtMs = 0;
                    _hostCaretFollow.OnEditorFrameCameForward(Environment.TickCount64);
                    _editorSurface?.ArmPlacementSettle(PlacementSettleMilliseconds);
                    UpdatePolling();
                    ScheduleReclaimStolenFocus();
                }

                else if (IsGhostPaletteWindow(window))
                {
                    // VBE7 programmatically brought an off-screen ghosted Locals or Watches
                    // floating palette forward (for example after confirming Add Watch); reclaim
                    // focus without treating it as the developer leaving the editor (#639).
                    ScheduleReclaimStolenFocus();
                }

                else
                {
                    // The developer went to the host. Only seeds the baseline if none exists yet
                    // so intermediate host foreground transitions (such as Access re-activating
                    // OMain 1-2ms before wndclass_desked_gsk, after VBE7 already moved the caret)
                    // cannot poison the comparison (#686).
                    _pendingIdleNativeCaretSyncAtMs = 0;
                    _hostCaretFollow.OnHostWindowCameForward(ToHostCaret(ActivePaneSelection()));
                }
            };

            // The title bar is the last thing in the window still announcing the product this one
            // replaced, and the editor rewrites it as the active module changes, so it is retaken
            // on every rename of that window rather than set once.
            /*
             * ANY rename in the editor retakes the title, not only a rename OF the title's window.
             *
             * This used to fire only when the renamed window WAS the frame the chrome owns, which
             * reads as the careful thing to do and meant the caption was taken over once at
             * start-up and never again. Two measurements, on 2026-08-07, between them explain it:
             *
             *   - a real rename arrives as `rename event for F10AF8` while the chrome owns
             *     13209A6, so the equality never holds and Apply is never called;
             *   - and overwriting 13209A6's caption by hand produces NO event at all, so that
             *     window's own renames do not reach this hook in the first place.
             *
             * The frame is retitled at the same moments its neighbours are, so their events are a
             * perfectly good cue for asking whether ours still says what we put there. Apply is
             * built for exactly this: it reads the caption, compares it against the one it last
             * wrote, and writes nothing when they match, so being asked often costs a string
             * compare and answers almost always no.
             *
             * An event rather than a tick, deliberately. A poll was tried here and removed: it
             * stops when the editor is idle, so it did not fix the case it was added for, and a
             * caption that changes at a known moment belongs on that moment.
             */
            _codePanes.CaptionChanged = _ => _hostChrome?.Apply();

            // Any destroy might have been a hidden pane, which the tracker's own picture cannot
            // show (it only holds panes it can match - the active one, in practice). A moment of
            // polls re-reads the object model's open list and republishes; the page skips the
            // rebuild when nothing changed, so a dying tooltip costs a diff and no work.
            _codePanes.WindowDestroyed = () =>
            {
                _resyncPanePolls = Math.Max(_resyncPanePolls, 2);
                _pollsRemaining = Math.Max(_pollsRemaining, (int)(1_000 / DebugPollMilliseconds));
                UpdatePolling();
            };

            _codePanes.SurfaceStirred = () =>
            {
                WatchNativeUnlockPrompt();
                SyncNativeImmediateState();
                CheckDesignerTabsForOutsideEdits();
            };

            _codePanes.Start();
        }

        catch (Exception ex)
        {
            Log.Error("code panes: tracking could not be started", ex);
        }
    }

    public void Stop()
    {
        if (_stopped)
        {
            return;
        }

        _stopped = true;
        FormDesignService.InvalidateControlMembers();
        _deferredDebugCommands.Clear();
        _returnAfterDeferredRestore = null;
        _pendingBreakpointRestores.Clear();
        _pendingUserBreakpointToggles.Clear();
        _deferredBreakpointRestores.Clear();

        static void RunCleanup(string step, Action action)
        {
            try
            {
                action();
            }

            catch (Exception ex)
            {
                Log.Warn($"session stop: {step} failed ({ex.GetType().Name}: {ex.Message})");
            }
        }

        RunCleanup("cancel resumed drag", () => CancelResumedDrag(notifyPage: false));
        RunCleanup("invalidate exported headers", () => Sync.ModuleSyncService.InvalidateExportedHeaders());
        RunCleanup("close native immediate popup", CloseNativeImmediateOnStop);
        RunCleanup("capture frame preferences", () => _framePreferences?.Capture(_frame));
        Log.Info("session stopping");

        // Stop the host-thread watchdog first so normal teardown pauses never log stall warnings.
        RunCleanup("dispose host watchdog", () =>
        {
            _hostWatchdog?.Dispose();
            _hostWatchdog = null;
        });

        // A download in flight is abandoned, not finished: the installer it would have started
        // can be fetched again next session, and nothing here outlives the host.
        RunCleanup("stop updates", StopUpdates);

        // First out: no debug request may land on a session mid-teardown. The inside door goes
        // with it, and BEFORE the automation references below - it hangs on the add-in object,
        // and clearing that property is itself a COM call.
        RunCleanup("retire inside door", RetireInsideDoor);
        RunCleanup("dispose api server", () =>
        {
            _apiServer?.Dispose();
            _apiServer = null;
        });

        // Before anything is torn down, and before the engine is stopped: whatever the developer
        // typed last must reach the module, or closing the host loses it. If stopped in Break Mode,
        // commit every Edit-and-Continue safe edit without raising a blocking Reset confirmation.
        RunCleanup("flush edits", () =>
        {
            if ((_inBreak || EffectiveProjectMode() == BreakMode) && _editorSurface?.HasPendingEdits == true)
            {
                TryCommitDeferredBreakEdits(out _, out _);
            }

            else
            {
                _editorSurface?.FlushEdits();
            }
        });

        // Order matters. Hooks and subclasses come out first, then windows, then automation
        // references, so nothing can call back into a half-released session.
        if (_analysis is not null)
        {
            var analysis = _analysis;
            _analysis = null;
            RunCleanup("dispose analysis", () => analysis
                .DisposeAsync()
                .AsTask()
                .Wait(TimeSpan.FromSeconds(3)));
        }

        RunCleanup("dispose native key guard", () =>
        {
            _nativeKeyGuardHook?.Dispose();
            _nativeKeyGuardHook = null;
        });

        RunCleanup("dispose frame subclass", () =>
        {
            _frameSubclass?.Dispose();
            _frameSubclass = null;
        });

        // The native menu and toolbar windows come back before the surface goes: a session
        // that stops - shutdown, disconnection, revival teardown - must leave the editor
        // whole, not silently menu-less.
        RunCleanup("restore native chrome bands", () => SetNativeChromeBands(visible: true));

        RunCleanup("dispose immediate reader", () =>
        {
            _immediateReader?.Dispose();
            _immediateReader = null;
        });

        // The reading thread stops before the palettes change back: a reader must not touch a
        // window mid-restoration. Its join is bounded - see GhostReaderThread.Dispose.
        RunCleanup("dispose ghost readers", () =>
        {
            _ghostReaders?.Dispose();
            _ghostReaders = null;
        });

        RunCleanup("restore locals palette", RestoreLocalsPalette);
        RunCleanup("restore watch palette", RestoreWatchPalette);

        // The windows and toolbars this session hid come back, after the palettes are the
        // editor's again. A host shutting down saves its arrangement after this, so an editor
        // opened without the add-in is the one the developer had (#191).
        RunCleanup("dispose native toggle", DisposeNativeToggle);
        RunCleanup("restore native layout", RestoreNativeLayout);

        RunCleanup("dispose type libraries", () =>
        {
            _typeLibraries?.Dispose();
            _typeLibraries = null;
        });

        // The palette owns a browser and a top-level window of its own; both go the same way
        // the surface's do, before the host can unload the library their code lives in.
        RunCleanup("dispose browser palette", () =>
        {
            _browserPalette?.Dispose();
            _browserPalette = null;
        });

        RunCleanup("dispose code panes", () =>
        {
            _codePanes?.Dispose();
            _codePanes = null;
        });

        // Cancel any in-flight hover; its worker owns disposal.
        var pendingHover = Interlocked.Exchange(ref _hoverCts, null);

        if (pendingHover is not null)
        {
            try
            {
                pendingHover.Cancel();
            }

            catch (ObjectDisposedException) { }
        }

        // The repository watchers tap the surface, so they go before it does.
        RunCleanup("dispose scm watches", DisposeScmWatches);

        RunCleanup("cleanup drag-export temp folders", () =>
        {
            foreach (var folder in _dragStagingFolders)
            {
                TryDeleteDirectory(folder);
            }

            _dragStagingFolders.Clear();
            Interop.ShellFileDrag.SweepStaleStagingDirectories(TimeSpan.FromMinutes(10));
        });

        RunCleanup("dispose host app", () =>
        {
            Interop.HostApplication.RememberEditor(null);
            _hostApp?.Dispose();
            _hostApp = null;
        });

        // The window is the host's, and an add-in that unloads should leave its title bar saying
        // what it said before. After the tracker, so nothing is left to put our name back on.
        RunCleanup("dispose host chrome", () =>
        {
            _hostChrome?.Dispose();
            _hostChrome = null;
        });

        // Before the editor tears its own windows down. The surface owns a browser and a window
        // parented to the editor frame; leaving them for the host to destroy leaves browser
        // processes with no parent and a window procedure in a library about to be unloaded.
        RunCleanup("dispose editor surface", () =>
        {
            _editorSurface?.Dispose();
            _editorSurface = null;
        });

        Log.Info("session stopped");
    }

    /// <summary>
    /// Records what the add-in can see. This is the first proof that the object model is reachable,
    /// and it is the first thing to read in a support log when a load goes wrong.
    /// </summary>
    private void ReportEnvironment()
    {
        try
        {
            var version = _editor.GetString("Version");
            Log.Info($"editor version {version ?? "unknown"}");
        }

        catch (Exception ex)
        {
            Log.Error("could not read the editor version", ex);
        }

        try
        {
            using var host = _editor.GetObject("MainWindow");
            var caption = host?.GetString("Caption");
            Log.Info($"main window caption '{caption ?? "unknown"}'");
        }

        catch (Exception ex)
        {
            Log.Error("could not read the main window", ex);
        }

        try
        {
            using var addins = _editor.GetObject("Addins");

            if (addins is not null)
            {
                var count = addins.GetInt32("Count");
                var connected = new List<string>();

                for (var i = 1; i <= count; i++)
                {
                    using var item = addins.GetItem(i);

                    if (item is null || !item.GetBool("Connect"))
                    {
                        continue;
                    }

                    var progId = item.GetString("ProgId");
                    var desc = item.GetString("Description");
                    connected.Add(
                        string.IsNullOrWhiteSpace(desc) ? (progId ?? $"#{i}") : $"{progId ?? $"#{i}"} ({desc})"
                    );
                }

                Log.Info(
                    connected.Count > 0
                        ? $"vbe add-ins connected ({connected.Count}/{count}): {string.Join(", ", connected)}"
                        : $"vbe add-ins connected (0/{count})"
                );
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"could not enumerate VBE add-ins ({ex.GetType().Name})");
        }
    }

    private void ReportOpenProjects()
    {
        try
        {
            using var projects = _editor.GetObject("VBProjects");

            if (projects is null)
            {
                Log.Warn("the editor exposed no project collection");
                return;
            }

            var count = projects.GetInt32("Count");
            Log.Info($"{count} project(s) loaded");

            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var project = projects.GetItem(i);

                    if (project is null)
                    {
                        continue;
                    }

                    var name = project.GetString("Name");

                    if (ProjectReader.IsLocked(project))
                    {
                        Log.Info($"  project '{name}' (locked)");
                        continue;
                    }

                    using var components = project.GetObject("VBComponents");
                    var componentCount = components?.GetInt32("Count") ?? 0;
                    Log.Info($"  project '{name}' with {componentCount} component(s)");
                }

                catch (Exception ex)
                {
                    Log.Warn($"  project {i} could not be inspected ({ex.GetType().Name}: {ex.Message})");
                }
            }
        }

        catch (Exception ex)
        {
            Log.Error("could not enumerate projects", ex);
        }
    }

    public void Dispose()
    {
        try
        {
            Stop();
        }

        catch (Exception ex)
        {
            Log.Warn($"session dispose: Stop failed ({ex.GetType().Name}: {ex.Message})");
        }

        // Reverse acquisition order: the tool window was obtained from the editor, so it goes first.
        try
        {
            _addIn?.Dispose();
        }

        catch (Exception ex)
        {
            Log.Warn($"session dispose: _addIn.Dispose failed ({ex.GetType().Name}: {ex.Message})");
        }

        try
        {
            Interop.HostApplication.RememberEditor(null);
            _editor.Dispose();
        }

        catch (Exception ex)
        {
            Log.Warn($"session dispose: _editor.Dispose failed ({ex.GetType().Name}: {ex.Message})");
        }

        FormDesignService.ClearLastWalk();

        try
        {
            _immediateAwayGate.Dispose();
        }

        catch (Exception ex)
        {
            Log.Warn($"session dispose: _immediateAwayGate.Dispose failed ({ex.GetType().Name}: {ex.Message})");
        }
    }
}
