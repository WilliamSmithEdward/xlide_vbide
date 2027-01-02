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

internal sealed partial class AddInSession
{
    /// <summary>
    /// Opens (or re-activates) a form's designer tab. Validates against the object model
    /// first: a name that is not a component, or a component that is not a form, is refused
    /// out loud rather than opening a tab whose every markup request would apologise.
    /// </summary>
    private void OpenDesignerTab(string moduleName, string? projectDisplay)
    {
        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;

        try
        {
            using var component = FindComponent(moduleName, projectId, out var owner);

            if (component is null)
            {
                _editorSurface?.Notify($"no component named {moduleName}");
                return;
            }

            if (component.GetInt32("Type") != 3)
            {
                _editorSurface?.Notify($"{moduleName} is not a UserForm, so it has no designer.");
                return;
            }

            // The component's own casing, so the strip and every later request agree with the
            // tree rather than with however the click spelled it.
            var cased = component.GetString("Name") ?? moduleName;
            var ownerId = owner ?? projectId ?? string.Empty;

            if (
                !_designerTabs.Any(
                    tab => string.Equals(tab.Module, cased, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(tab.ProjectId, ownerId, StringComparison.OrdinalIgnoreCase)
                )
            )
            {
                _designerTabs.Add((cased, ownerId));
                Log.Info($"designer tab: opened {cased}");
            }

            _hostCaretFollow.CancelFollow();
            _pendingIdleNativeCaretSyncAtMs = 0;
            _lastNativeActive = (_editorSurface?.Module, _shownProject);
            _activeDesignerTab = (cased, ownerId);
            _activeHistoryTab = null;
            _activePqTab = null;

            // The native designer's click selects the form in the Properties window; the
            // designer tab does the same (queued 2026-08-13, when a probe showed the panel
            // holding a prior component over an active designer tab).
            _propertiesTarget = cased;
            _propertiesProject = ownerId;
            _propertiesControl = null;

            PublishModules();
            PublishProperties();
        }

        catch (Exception ex)
        {
            Log.Info($"designer tab: {moduleName} would not open ({ex.GetType().Name})");
            _editorSurface?.Notify($"The designer of {moduleName} could not be read.");
        }
    }

    /// <summary>
    /// An open designer tab follows every xlide-side change to its form: the designer routes
    /// funnel through here after a successful mutation and the tab re-projects, which is what
    /// keeps the markup and the visual current without anyone re-activating the tab. What comes
    /// from OUTSIDE the funnel is caught by the fingerprint below instead - and lands here too,
    /// so this is also where the ANALYSIS learns the form moved.
    /// </summary>
    private static string DesignerFingerprintKey(string? projectId, string moduleName) =>
        $"{projectId ?? string.Empty}\0{moduleName}";

    private void RefreshDesignerTabFor(string moduleName, string? projectId = null)
    {
        // The engine's seed carries the form's control list, so a designer mutation is an
        // analysis change whether or not any tab is open: without this poke a removed control
        // kept resolving as a ghost - completion, diagnostics and paint all serving the stale
        // list - until an unrelated module write happened to run a pass (the 2026-08-19 hunt).
        // Cheap when nothing material moved: the pass's sameness gate compares the walked
        // control list (SeedOf), so a geometry-only drag costs one comparison, not an analysis.
        FormDesignService.InvalidateControlMembers(moduleName);
        _analysis?.Reanalyse();

        var tabs = _designerTabs
            .Where(
                t => string.Equals(t.Module, moduleName, StringComparison.OrdinalIgnoreCase)
                    && (projectId is null || string.Equals(t.ProjectId, projectId, StringComparison.OrdinalIgnoreCase))
            )
            .ToArray();

        foreach (var tab in tabs)
        {
            // The tab is about to re-project whatever the form holds, so the prior liveness key is
            // dropped now (avoiding a false alarm before the queued projection runs) and re-seeded
            // inside PublishFormMarkup from the same walk that feeds the tab.
            _designerFingerprints.Remove(DesignerFingerprintKey(tab.ProjectId, tab.Module));
            PublishFormMarkup(tab.Module, DisplayFromProjectId(tab.ProjectId));

            // AND THE PANEL IS THE OTHER HALF OF THE SAME PICTURE. A control removed through the
            // api left the panel describing it - name, geometry, font and all - because only the
            // TAB was re-projected (found in the 2026-08-16 hunt). The panel's own publish
            // already falls back to the form when the control it is aimed at is gone, so this
            // needs to ask it rather than to duplicate the check.
            if (
                _propertiesControl is { Length: > 0 }
                && string.Equals(_propertiesTarget, tab.Module, StringComparison.OrdinalIgnoreCase)
                && (_propertiesProject is null
                    || string.Equals(_propertiesProject, tab.ProjectId, StringComparison.OrdinalIgnoreCase))
            )
            {
                PublishProperties();
            }
        }
    }

    /// <summary>Last projected control name -> friendly type map per designer tab, used in Break Mode when COM blocks OpenDesigner.</summary>
    private readonly Dictionary<string, Dictionary<string, string>> _lastDesignerControlTypes = new(
        StringComparer.OrdinalIgnoreCase
    );

    /// <summary>
    /// The last cheap key each open designer tab's form answered, so an edit made OUTSIDE this
    /// product's funnel can be noticed. Keyed by project id and module name so two open
    /// workbooks carrying a form of the same name do not overwrite each other's fingerprint.
    /// </summary>
    private readonly Dictionary<string, string> _designerFingerprints = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>When the liveness check last ran, and the shortest gap between two of them.</summary>
    private long _lastDesignerCheck;
    private const int DesignerCheckFloorMilliseconds = 500;

    /// <summary>
    /// Asks whether a form changed behind the product's back, and re-projects the tab if it did.
    ///
    /// THE ONE EDIT THE FUNNEL CANNOT SEE. Every designer mutation xlide makes re-projects its
    /// tab; a change made in the native designer underneath goes round all of it, and no event in
    /// the object model announces one - a form has no revision counter the way a code pane does.
    /// So it is ASKED, and the question has to be cheap enough and rare enough to be free.
    ///
    /// RARE: this runs on a window appearing or going, which is what the pane tracker already
    /// refreshes on, and NOT on a move, which is the event a resize drag fires thousands of. A
    /// native designer session is bracketed by exactly those events - the window is shown, edited,
    /// and hidden or destroyed - so the closing bracket is where an outside edit is caught. What
    /// is deliberately NOT covered: an edit made while the xlide tab is on screen, which cannot
    /// happen, because the surface covers the frame the native designer would draw in.
    ///
    /// CHEAP: the key is each control's name and bounds, nothing else - see FingerprintOf - so a
    /// check is about half a projection and only pays for a re-projection when it differs. With
    /// no designer tab open it costs one dictionary lookup and returns.
    /// </summary>
    private void CheckDesignerTabsForOutsideEdits() => CheckDesignerTabsForOutsideEdits(false);

    /// <summary>
    /// The check, with the floor optionally stood down - which is what an api caller wants: a
    /// probe asking "is the tab current" must not be told "checked half a second ago".
    /// Answers the modules it found changed.
    /// </summary>
    internal List<string> CheckDesignerTabsForOutsideEdits(bool now)
    {
        var stale = new List<string>();

        if (
            _designerTabs.Count == 0
            || _stopped
            || !DesignerRunGuard.ShouldRunOutsideEditCheck(
                _nativeVbeMode,
                forceNow: now,
                IsDesignerAccessBlocked(ignoreRecentLaunch: now)
            )
        )
        {
            return stale;
        }

        // A FLOOR BETWEEN CHECKS, because these events arrive in bursts: a tooltip appearing and
        // dying is two of them, and a menu opening is several. Half a second means a burst costs
        // one check, and it costs nothing that matters to the thing being watched - a native
        // designer session lasts seconds at least, and its closing bracket is what catches it.
        var at = Environment.TickCount64;

        if (!now && at - _lastDesignerCheck < DesignerCheckFloorMilliseconds)
        {
            return stale;
        }

        _lastDesignerCheck = at;

        foreach (var tab in _designerTabs.ToArray())
        {
            try
            {
                var shape = WithFormDesigner<string?>(
                    tab.Module,
                    tab.ProjectId,
                    (_, designer, _) => FormDesignService.FingerprintOf(designer),
                    _ => null
                );

                if (shape is null)
                {
                    // A form that would not answer is not a form that changed. Treating a failed
                    // read as a difference would re-project for ever on a form mid-teardown.
                    continue;
                }

                var fpKey = DesignerFingerprintKey(tab.ProjectId, tab.Module);

                if (_designerFingerprints.TryGetValue(fpKey, out var before) && before == shape)
                {
                    continue;
                }

                _designerFingerprints[fpKey] = shape;

                if (before is not null)
                {
                    Log.Info($"designer: {tab.Module} changed outside xlide, re-projecting its tab");
                    stale.Add(tab.Module);

                    // The key is put back AFTER the refresh, which forgets it: this check already
                    // knows the answer, and re-seeding it here saves the next check a walk.
                    RefreshDesignerTabFor(tab.Module, tab.ProjectId);
                    _designerFingerprints[fpKey] = shape;
                }
            }

            catch (Exception why)
            {
                Log.Verbose($"designer: {tab.Module} would not answer a liveness check ({why.Message.Trim()})");
            }
        }

        return stale;
    }

    /// <summary>
    /// Bring to Front / Send to Back from the canvas: MSForms' own ZOrder, on the model.
    ///
    /// The one canvas gesture that does NOT write the document, because the dialect cannot say
    /// what it does: the Controls collection a projection walks is not in z-order and does not
    /// move when ZOrder is called (measured 2026-08-16, proved on the running form by two
    /// overlapping labels swapping which was on top). So this is a property-panel-shaped edit -
    /// straight at the model, effective at once, no Ctrl+S in between - and the canvas cannot
    /// draw the result, which is recorded rather than papered over.
    /// </summary>
    private void OnDesignerZOrder(string moduleName, string? projectDisplay, string controlName, bool toFront)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;
        surface.RunOnHostThread(() =>
        {
            try
            {
                WithFormDesigner(
                    moduleName,
                    projectId,
                    (_, designer, _) =>
                    {
                        if (!FormDesignService.ZOrderControl(designer, controlName, toFront))
                        {
                            surface.Notify($"no control named {controlName} on {moduleName}");
                            return false;
                        }

                        surface.Notify($"{controlName} moved to the {(toFront ? "front" : "back")}.");
                        Log.Info($"designer: {controlName} to the {(toFront ? "front" : "back")} on {moduleName}");
                        return true;
                    },
                    reason =>
                    {
                        surface.Notify(reason);
                        return false;
                    }
                );
            }

            catch (Exception why)
            {
                surface.Notify($"{controlName} could not be moved: {why.Message.Trim()}");
            }
        });
    }

    /// <summary>
    /// One property of one control, written from a designer surface - today the tab-order dialog,
    /// whose Move Up is a TabIndex write and nothing else. It goes through the same
    /// SetControlProperty the Properties panel and the api route use, so a reorder cannot be a
    /// third way of writing a control's property, and the open tab re-projects afterwards.
    /// </summary>
    private void OnDesignerSetProperty(
        string moduleName,
        string? projectDisplay,
        string controlName,
        string property,
        string value
    )
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;
        surface.RunOnHostThread(() =>
        {
            try
            {
                var updated = WithFormDesigner<string?>(moduleName, projectId, (component, designer, _) => FormDesignService.SetControlProperty(component, designer, controlName, property, value, null), reason =>
                {
                    surface.Notify(reason);
                    return null;
                });

                if (updated is not null)
                {
                    Log.Info($"designer: {controlName}.{property} is {updated} on {moduleName}");
                    RefreshDesignerTabFor(moduleName, projectId);
                }
            }

            catch (Exception why)
            {
                surface.Notify($"{controlName}.{property} could not be set: {why.Message.Trim()}");
            }
        });
    }

    /// <summary>
    /// The canvas's double-click: the control's default event handler in the code-behind,
    /// written when it is not there and shown either way - the native designer's own
    /// gesture. The form's own handlers answer to "UserForm" whatever the form is called,
    /// which is VBA's convention rather than ours.
    /// </summary>
    private void OnDesignerEventStub(string moduleName, string? projectDisplay, string? controlName)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;

        surface.RunOnHostThread(
            () =>
            {
                var inBreakMode = !DialogWatch.HasAnyRunningForm()
                    && (ProjectModeOf(projectId) == BreakMode || EffectiveProjectMode() == BreakMode);

                // Allow Break Mode through: OnDesignerEventStub resolves control types from the
                // cached projection and stages break-deferred code-behind stubs without touching
                // the MSForms COM designer. Only block Run Mode / active runtime UserForms (#686).
                if (IsDesignerAccessBlocked() && !inBreakMode)
                {
                    surface.Notify("Cannot apply form changes while the project or a UserForm is running.");
                    return;
                }

                // The form's code edits first: the stub is written onto the module as the workbook
                // holds it, and the sync that follows replaces the page's copy - typing in the code
                // tab that had not reached the workbook yet would have gone with it (#105's hunt).
                surface.FlushEdits();

                try
                {
                    using var component = FindComponent(moduleName, projectId, out var ownerProject);

                    if (component is null)
                    {
                        surface.Notify($"no component named {moduleName}");
                        return;
                    }

                    var owner = "UserForm";
                    var defaultEvent = "Click";

                    if (controlName is { Length: > 0 })
                    {
                        var resolvedId = ownerProject ?? projectId ?? string.Empty;
                        var cacheKey = DesignerFingerprintKey(resolvedId, moduleName);
                        var resolvedCachedType = _lastDesignerControlTypes.TryGetValue(cacheKey, out var cachedMap)
                            && cachedMap.TryGetValue(controlName, out var cachedType)
                            ? cachedType
                            : null;

                        if (inBreakMode)
                        {
                            // VBE7 refuses Designer COM opens while execution is paused in Break
                            // Mode. Use the last projected control-type map so double-clicking a
                            // control on the Designer canvas stages its break-deferred event stub
                            // cleanly instead of failing with "no control named ..." (#686).
                            owner = controlName;
                            defaultEvent = resolvedCachedType is not null
                                ? FormDesignService.DefaultEventFor(resolvedCachedType)
                                : "Click";
                        }

                        else
                        {
                            DispatchObject? designer = null;
                            var missingControl = false;

                            try
                            {
                                designer = FormDesignService.OpenDesigner(component);

                                if (designer is null)
                                {
                                    if (resolvedCachedType is not null)
                                    {
                                        owner = controlName;
                                        defaultEvent = FormDesignService.DefaultEventFor(resolvedCachedType);
                                    }

                                    else
                                    {
                                        missingControl = true;
                                    }
                                }

                                else
                                {
                                    using var control = FormDesignService.FindControlNamed(designer, controlName, 0);

                                    if (control is null)
                                    {
                                        missingControl = true;
                                    }

                                    else
                                    {
                                        owner = controlName;
                                        defaultEvent = FormDesignService.DefaultEventFor(
                                            FormDesignService.FriendlyTypeOf(control)
                                        );
                                    }
                                }
                            }

                            finally
                            {
                                var touched = designer is not null;
                                designer?.Dispose();

                                if (touched)
                                {
                                    FormDesignService.KeepDesignerDown(component);
                                }
                            }

                            if (missingControl)
                            {
                                surface.Notify($"no control named {controlName} on {moduleName}");
                                return;
                            }
                        }
                    }

                    var display = projectDisplay ?? DisplayFromProjectId(projectId);
                    var nativeSource = ProjectReader.ReadSource(component) ?? string.Empty;
                    var source = surface.TryGetPendingDocText(moduleName, display, out var pendingStubSource)
                        ? pendingStubSource
                        : nativeSource;
                    var at = EventHandlers.Find(source, owner, defaultEvent);

                    if (at >= 0)
                    {
                        // Standing already: the gesture navigates, never duplicates.
                        _hostCaretFollow.CancelFollow();
                        _lastHostCaretSentTickMs = Environment.TickCount64;
                        ShowModuleInSurface(moduleName, projectId);
                        surface.Select(moduleName, display, at + 2, 1, at + 2, 1);
                        return;
                    }

                    var bare = source.TrimEnd('\r', '\n');
                    var stub = $"Private Sub {owner}_{defaultEvent}()\r\n\r\nEnd Sub";
                    var text = bare.Length == 0 ? $"{stub}\r\n" : $"{bare}\r\n\r\n{stub}\r\n";

                    if (ProjectModeOf(projectId) == BreakMode)
                    {
                        _hostCaretFollow.CancelFollow();
                        _lastHostCaretSentTickMs = Environment.TickCount64;
                        ShowModuleInSurface(moduleName, projectId);

                        if (surface.ApplyDeferredHostEdit(moduleName, display, text))
                        {
                            _analysis?.Reanalyse();
                            Log.Info(
                                $"designer: staged break-deferred event stub {owner}_{defaultEvent} on {moduleName}"
                            );
                            var deferredLine = text
                                .Replace("\r\n", "\n")
                                .TrimEnd('\n')
                                .Split('\n').Length
                                - 1;
                            surface.Select(moduleName, display, deferredLine, 1, deferredLine, 1);
                            return;
                        }
                    }

                    if (WriteModule(moduleName, text, projectId, hostRewrite: true) is { } refused)
                    {
                        surface.Notify($"The event handler could not be written: {refused}");
                        return;
                    }

                    Log.Info($"designer: event stub {owner}_{defaultEvent} on {moduleName}");
                    _hostCaretFollow.CancelFollow();
                    _lastHostCaretSentTickMs = Environment.TickCount64;
                    ShowModuleInSurface(moduleName, projectId);
                    var targetLine = text
                        .Replace("\r\n", "\n")
                        .TrimEnd('\n')
                        .Split('\n').Length
                        - 1;
                    surface.Select(moduleName, display, targetLine, 1, targetLine, 1);
                }

                catch (Exception ex)
                {
                    Log.Error($"designer: the event stub on {moduleName} failed", ex);
                    surface.Notify("The event handler could not be written.");
                }
            }
        );
    }

    /// <summary>
    /// Answers the code window's Object list (#101): the objects a module can handle events of,
    /// with each one's events, from the engine's live copy of the module.
    /// </summary>
    private void OnCodeObjectsRequested(int requestId, string moduleName, string? projectDisplay, string? text)
    {
        var surface = _editorSurface;

        if (surface is null || _analysis is not { } analysis)
        {
            _editorSurface?.ShowCodeObjects(requestId, [], failed: true);
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay);
        _ = Task.Run(async () =>
        {
            SurfaceCodeObject[] objects = [];
            var failed = false;

            try
            {
                using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                var answered = await analysis
                    .CodeObjectsAsync(moduleName, projectId, text, deadline.Token)
                    .ConfigureAwait(false);

                if (answered is null)
                {
                    failed = true;
                }

                else
                {
                    objects = [.. answered.Select(one => new SurfaceCodeObject(one.Name, [.. one.Events.Select(e => new SurfaceCodeObjectEvent(e.Name, e.Params))], one.DefaultEvent))];
                }

                Log.Info(failed ? $"codeObjects: {moduleName} -> no answer (no engine, or no such module)" : $"codeObjects: {moduleName} -> {objects.Length} object(s): {string.Join(", ", objects.Select(one => one.Name))}");
            }

            catch (Exception ex)
            {
                failed = true;
                Log.Info($"codeObjects: {moduleName} failed ({ex.GetType().Name})");
            }

            surface.RunOnHostThread(() => surface.ShowCodeObjects(requestId, objects, failed));
        });
    }

    /// <summary>
    /// An event picked in the code window's Procedure list (#101): the caret goes to its handler,
    /// which is written first when the module has none - `Private Sub Object_Event(params)`, the
    /// declaration the native editor writes, with the parameters the engine reads from the type
    /// library. The event is looked up again here rather than taken from the page, so a stub can
    /// only ever be one of the events the object really raises.
    /// </summary>
    private void OnEventHandlerRequested(string moduleName, string? projectDisplay, string objectName, string eventName)
    {
        if (_editorSurface is not { } surface || _analysis is not { } analysis)
        {
            return;
        }

        // The edits first: the handler is looked for, and written, against the text on screen.
        surface.FlushEdits();
        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;

        // Looked up in the module's effective text (including any deferred Break Mode edits), not
        // the engine's seeded copy, which lags a change made outside the page until the next pass.
        string? source;
        var eventDisplay = projectDisplay ?? DisplayFromProjectId(projectId);

        if (surface.TryGetPendingDocText(moduleName, eventDisplay, out var pendingEventSource))
        {
            source = pendingEventSource;
        }

        else
        {
            using var component = FindComponent(moduleName, projectId, out _);
            source = component is null ? null : ProjectReader.ReadSource(component);
        }

        _ = Task.Run(
            async () =>
            {
                EngineCodeObjectEvent? found = null;
                IReadOnlySet<string> handlers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                try
                {
                    using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                    var objects = await analysis
                        .CodeObjectsAsync(moduleName, projectId, source, deadline.Token)
                        .ConfigureAwait(false);
                    found = objects
                        ?.FirstOrDefault(one => string.Equals(one.Name, objectName, StringComparison.OrdinalIgnoreCase))
                        ?.Events.FirstOrDefault(
                            one => string.Equals(one.Name, eventName, StringComparison.OrdinalIgnoreCase)
                        );
                    // Every handler the module's objects can have: the placement orders a new one among
                    // the handlers, and an ordinary procedure is not one.
                    handlers = (objects ?? [])
                        .SelectMany(one => one.Events.Select(e => $"{one.Name}_{e.Name}"))
                        .ToHashSet(StringComparer.OrdinalIgnoreCase);

                    if (found is null)
                    {
                        Log.Info(
                            objects is null
                                ? $"eventHandler: {moduleName} {objectName}_{eventName} not looked up (no engine answer)"
                                : $"eventHandler: {moduleName} lists no {objectName}_{eventName} (objects: {string.Join(", ", objects.Select(one => one.Name))})"
                        );
                    }
                }

                catch (Exception ex)
                {
                    Log.Info(
                        $"eventHandler: {moduleName} {objectName}_{eventName} could not be looked up ({ex.GetType().Name})"
                    );
                }

                surface.RunOnHostThread(
                    () => WriteOrGoToEventHandler(surface, moduleName, projectId, objectName, found, handlers)
                );
            }
        );
    }

    private void WriteOrGoToEventHandler(
        EditorSurface surface,
        string moduleName,
        string? projectId,
        string objectName,
        EngineCodeObjectEvent? found,
        IReadOnlySet<string> handlers
    )
    {
        if (found is null)
        {
            surface.Notify($"{objectName} has no event of that name.");
            return;
        }

        try
        {
            using var component = FindComponent(moduleName, projectId, out _);

            if (component is null)
            {
                surface.Notify($"no component named {moduleName}");
                return;
            }

            var display = DisplayFromProjectId(projectId);
            var nativeSource = ProjectReader.ReadSource(component) ?? string.Empty;
            var source = surface.TryGetPendingDocText(moduleName, display, out var pendingHandlerSource)
                ? pendingHandlerSource
                : nativeSource;
            var handler = $"{objectName}_{found.Name}";

            // Standing already, in any spelling of its declaration: the pick goes there.
            var at = EventHandlers.Find(source, objectName, found.Name);

            if (at >= 0)
            {
                Log.Info($"eventHandler: {handler} stands at line {at + 1} of {moduleName}; going there");
                _hostCaretFollow.CancelFollow();
                _lastHostCaretSentTickMs = Environment.TickCount64;
                ShowModuleInSurface(moduleName, projectId);
                surface.Select(moduleName, display, at + 2, 1, at + 2, 1);
                return;
            }

            var (text, header) = EventHandlers.Place(source, objectName, found.Name, found.Params, handlers);

            if (ProjectModeOf(projectId) == BreakMode)
            {
                _hostCaretFollow.CancelFollow();
                _lastHostCaretSentTickMs = Environment.TickCount64;
                ShowModuleInSurface(moduleName, projectId);

                if (surface.ApplyDeferredHostEdit(moduleName, display, text))
                {
                    _analysis?.Reanalyse();
                    Log.Info($"eventHandler: staged break-deferred {handler} in {moduleName} at line {header}");
                    surface.Select(moduleName, display, header + 1, 1, header + 1, 1);
                    return;
                }
            }

            if (WriteModule(moduleName, text, projectId, hostRewrite: true) is { } refused)
            {
                surface.Notify($"The event handler could not be written: {refused}");
                return;
            }

            Log.Info($"eventHandler: wrote {handler} in {moduleName} at line {header}");
            _hostCaretFollow.CancelFollow();
            _lastHostCaretSentTickMs = Environment.TickCount64;
            ShowModuleInSurface(moduleName, projectId);
            surface.Select(moduleName, display, header + 1, 1, header + 1, 1);
        }

        catch (Exception ex)
        {
            Log.Error($"eventHandler: {objectName}_{found.Name} in {moduleName} failed", ex);
            surface.Notify("The event handler could not be written.");
        }
    }

    /// <summary>Closes a designer tab, by name; closing what is not open changes nothing.</summary>
    private void CloseDesignerTab(string moduleName, string? projectDisplay)
    {
        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject ?? string.Empty;

        var removed = _designerTabs.RemoveAll(
            tab => string.Equals(tab.Module, moduleName, StringComparison.OrdinalIgnoreCase)
                && string.Equals(tab.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)
        );

        if (
            _activeDesignerTab is { } shown
            && string.Equals(shown.Module, moduleName, StringComparison.OrdinalIgnoreCase)
            && string.Equals(shown.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)
        )
        {
            _activeDesignerTab = null;
        }

        if (removed > 0)
        {
            var key = DesignerFingerprintKey(projectId, moduleName);
            _designerFingerprints.Remove(key);
            _deferredDesignerMarkup.Remove(key);
            _designerMarkupPublished.Remove(key);
            _lastDesignerControlTypes.Remove(key);
            Log.Info($"designer tab: closed {moduleName}");
            PublishModules();
        }
    }

    /// <summary>
    /// The markup tab's Ctrl+S: the document applied to the live form through the SAME service
    /// the api's applyMarkup route wraps, so the two paths are one operation by construction.
    /// The outcome goes back first, then a fresh projection - even when the apply stopped
    /// partway, because what LANDED is on the form and the tab must show the truth.
    /// </summary>
    private void ApplyFormMarkup(string moduleName, string? projectDisplay, string markup)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;

        surface.RunOnHostThread(
            () =>
            {
                if (IsDesignerAccessBlocked(ignoreRecentLaunch: true))
                {
                    surface.PublishFormMarkupApplied(
                        moduleName,
                        projectDisplay,
                        false,
                        [],
                        [],
                        0,
                        "Cannot apply form changes while the project or a UserForm is running."
                    );
                    return;
                }

                try
                {
                    using var component = FindComponent(moduleName, projectId, out var owner);

                    if (component is null)
                    {
                        surface.PublishFormMarkupApplied(
                            moduleName,
                            projectDisplay,
                            false,
                            [],
                            [],
                            0,
                            $"no component named {moduleName}"
                        );
                        CloseDesignerTab(moduleName, projectDisplay);
                        return;
                    }

                    if (component.GetInt32("Type") != 3)
                    {
                        surface.PublishFormMarkupApplied(
                            moduleName,
                            projectDisplay,
                            false,
                            [],
                            [],
                            0,
                            $"{moduleName} is not a UserForm"
                        );
                        return;
                    }

                    var display = DisplayFromProjectId(owner ?? projectId);
                    var outcome = FormDesignService.ApplyMarkup(component, moduleName, markup);
                    Log.Info(
                        $"form markup: apply to {moduleName} "
                            + $"{(outcome.Ok ? "ok" : "stopped")}: +{outcome.Added.Count} -{outcome.Removed.Count} set {outcome.Set}"
                            + (outcome.Refused is null ? string.Empty : $" ({outcome.Refused})")
                    );

                    surface.PublishFormMarkupApplied(
                        moduleName,
                        display,
                        outcome.Ok,
                        outcome.Added,
                        outcome.Removed,
                        outcome.Set,
                        outcome.Refused
                    );

                    // The fresh projection, unless nothing was touched: a parse refusal changes
                    // no state, and the republish would clobber the developer's document with
                    // the pre-edit text while they are looking at the refusal it earned.
                    if (!outcome.ParseFailed)
                    {
                        _designerFingerprints.Remove(DesignerFingerprintKey(owner ?? projectId, moduleName));
                        PublishFormMarkup(moduleName, display);

                        // The funnel's other mouth: this path publishes directly rather than
                        // through RefreshDesignerTabFor, so it pokes the analysis itself - the
                        // seed carries the control list, and an apply may have changed it.
                        FormDesignService.InvalidateControlMembers(moduleName);
                        _analysis?.Reanalyse();
                    }
                }

                catch (Exception ex)
                {
                    Log.Warn($"form markup: apply to {moduleName} failed ({ex.GetType().Name})");
                    surface.PublishFormMarkupApplied(
                        moduleName,
                        projectDisplay,
                        false,
                        [],
                        [],
                        0,
                        "the apply failed before it could start"
                    );
                }
            }
        );
    }

    /// <summary>
    /// The markup tab's text: the form walked into the markup layer's language, or the reason
    /// it could not be. Same conversion rule as PublishDocument below, same thread rule.
    /// </summary>
    private readonly Dictionary<string, (string Module, string? ProjectDisplay)> _deferredDesignerMarkup = new(
        StringComparer.OrdinalIgnoreCase
    );
    private readonly HashSet<string> _designerMarkupPublished = new(StringComparer.OrdinalIgnoreCase);

    private void FlushDeferredDesignerMarkup()
    {
        if (_deferredDesignerMarkup.Count == 0 || IsDesignerAccessBlocked())
        {
            return;
        }

        var pending = _deferredDesignerMarkup.Values.ToArray();
        _deferredDesignerMarkup.Clear();

        foreach (var (module, display) in pending)
        {
            PublishFormMarkup(module, display);
        }
    }

    private void PublishFormMarkup(string moduleName, string? projectDisplay)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;

        surface.RunOnHostThread(
            () =>
            {
                var deferredKey = DesignerFingerprintKey(projectId, moduleName);

                if (IsDesignerAccessBlocked())
                {
                    var firstDefer = !_deferredDesignerMarkup.ContainsKey(deferredKey);
                    _deferredDesignerMarkup[deferredKey] = (moduleName, projectDisplay);
                    UpdatePolling();

                    if (firstDefer)
                    {
                        Log.Info($"form markup: deferred {moduleName} while a project or UserForm is running");
                    }

                    if (!_designerMarkupPublished.Contains(deferredKey))
                    {
                        surface.PublishFormMarkup(
                            moduleName,
                            projectDisplay,
                            null,
                            "Cannot read form design while the project or a UserForm is running."
                        );
                    }

                    return;
                }

                _deferredDesignerMarkup.Remove(deferredKey);

                try
                {
                    using var component = FindComponent(moduleName, projectId, out var owner);

                    if (component is null)
                    {
                        surface.PublishFormMarkup(moduleName, projectDisplay, null, $"no component named {moduleName}");
                        // A designer tab whose form is gone is a corpse; the request that found
                        // out is the moment it is collected.
                        CloseDesignerTab(moduleName, projectDisplay);
                        return;
                    }

                    // ONE walk feeds both halves of the designer tab: the text is Print of the
                    // spec the visual renders, so they cannot describe two moments of the form.
                    var spec = FormDesignService.SpecOf(component, moduleName, out var reason, _controlDefaults);

                    /*
                     * A FORM MID-TEARDOWN ANSWERS "HAS NO DESIGNER", and the reason used to go
                     * straight onto the canvas and stay there (the owner, 2026-08-16: "sometimes I
                     * see an overlay that says entryform2 has no designer" - EntryForm2 being a
                     * suite's form, removed while its tab was open).
                     *
                     * The component is still in the collection for a moment after a Remove, so the
                     * corpse check above does not catch it; what the walk finds is a component whose
                     * Designer will not answer. That is indistinguishable HERE from the first-touch
                     * flake the suite has a row for, so it is asked once more before being believed:
                     * a form that is going answers the same way twice and its tab is collected, and
                     * a form that was merely slow answers properly the second time and nothing is
                     * said at all.
                     */
                    if (spec is null)
                    {
                        using var again = FindComponent(moduleName, projectId, out var stillOwned);
                        spec = again is null
                            ? null
                            : FormDesignService.SpecOf(again, moduleName, out reason, _controlDefaults);

                        if (spec is null)
                        {
                            /*
                             * STILL IN THE COLLECTION MEANS STILL ALIVE, and that is the difference
                             * the two asks above cannot see.
                             *
                             * Asking twice separates a slow answer from a settled one by COUNT, not by
                             * TIME: both calls land in the same instant, so a form mid-teardown - its
                             * designer torn down and about to come back, right after a Run closes -
                             * answers "no designer" both times and had its tab collected for good.
                             * That is #62, and it cost about half the suite runs on 2026-08-17.
                             *
                             * A REMOVED component leaves the collection shortly; a torn-down one does
                             * not. So the collection is what is asked, and a component that is still
                             * there keeps its tab: the next projection finds the designer back and
                             * publishes normally. A tab is only collected once the component itself
                             * has gone, which is the case the row "a removed form leaves no tab
                             * standing" is about.
                             */
                            if (again is not null)
                            {
                                Log.Info(
                                    $"form markup: {moduleName} has no designer just now ({reason}), "
                                        + "but the component is still there - keeping its tab"
                                );
                                surface.PublishFormMarkup(moduleName, projectDisplay, null, reason);
                                return;
                            }

                            Log.Info($"form markup: {moduleName} is gone ({reason}); collecting its tab");
                            surface.PublishFormMarkup(moduleName, projectDisplay, null, reason);
                            CloseDesignerTab(moduleName, projectDisplay);
                            return;
                        }

                        owner = stillOwned ?? owner;
                    }

                    var shape = FormDesignService.lastWalkFingerprint;
                    var markup = Core.Forms.FormMarkup.Print(spec);
                    Log.Info(
                        $"form markup: publishing {moduleName}, {(markup?.Length ?? 0)} char(s), "
                            + $"{spec?.Controls.Count ?? 0} control(s){(reason is null ? "" : $" ({reason})")}"
                    );
                    var resolvedProjectId = owner ?? projectId ?? string.Empty;
                    var resolvedKey = DesignerFingerprintKey(resolvedProjectId, moduleName);
                    _designerMarkupPublished.Add(resolvedKey);
                    _designerMarkupPublished.Add(deferredKey);

                    if (spec is not null)
                    {
                        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                        foreach (var ctrl in spec.Controls)
                        {
                            if (!string.IsNullOrEmpty(ctrl.Name) && !string.IsNullOrEmpty(ctrl.Type))
                            {
                                map[ctrl.Name] = ctrl.Type;
                            }
                        }

                        _lastDesignerControlTypes[resolvedKey] = map;
                    }

                    surface.PublishFormMarkup(
                        moduleName,
                        DisplayFromProjectId(owner ?? projectId),
                        markup,
                        reason,
                        spec
                    );

                    if (shape is not null)
                    {
                        foreach (var tab in _designerTabs)
                        {
                            if (
                                string.Equals(tab.Module, moduleName, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(tab.ProjectId, resolvedProjectId, StringComparison.OrdinalIgnoreCase)
                            )
                            {
                                _designerFingerprints[DesignerFingerprintKey(tab.ProjectId, tab.Module)] = shape;
                            }
                        }
                    }
                }

                catch (Exception ex)
                {
                    Log.Verbose($"form markup: {moduleName} could not be published ({ex.GetType().Name})");
                    surface.PublishFormMarkup(moduleName, projectDisplay, null, "the form could not be read");
                }
            }
        );
    }

    /// <summary>
    /// Gives the page a module's text without activating it.
    ///
    /// The page holds a module's text once it has been ACTIVATED, so a workspace opened onto eight
    /// modules holds one - and anything that draws a module it is not showing (peeking a
    /// definition, previewing a reference) had nothing to draw. Answered without touching which
    /// pane is active, because being taken to what you asked to look at is the whole complaint.
    /// </summary>
    private void PublishDocument(string moduleName, string? projectDisplay)
    {
        if (_editorSurface is not { } surface)
        {
            return;
        }

        // The page names a workbook the way it is shown; the object model wants the project's own
        // identity. Every other route that takes a project from the page converts here, and this
        // one did not - so the component was never found and the answer never came (2026-08-07).
        var projectId = ProjectIdFromDisplay(projectDisplay) ?? _shownProject;

        surface.RunOnHostThread(() =>
        {
            try
            {
                using var component = FindComponent(moduleName, projectId, out var owner);
                var text = component is null ? null : ProjectReader.ReadSource(component);

                if (text is null)
                {
                    Log.Info($"document: {moduleName} could not be found to publish");
                    return;
                }

                Log.Info($"document: publishing {moduleName}, {text.Length} char(s), without activating it");
                surface.Publish(moduleName, DisplayFromProjectId(owner ?? projectId), text);
            }

            catch (Exception ex)
            {
                Log.Verbose($"document: {moduleName} could not be published ({ex.GetType().Name})");
            }
        });
    }
}
