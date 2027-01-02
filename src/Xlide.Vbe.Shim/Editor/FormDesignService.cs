using System.Runtime.InteropServices;
using Xlide.Vbe.Core.Forms;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// The PRODUCT side of the form markup: a UserForm walked into Core's FormSpec and printed as
/// text, for the markup tab. The api door's designer routes carry the rich diagnostic walk
/// (every colour, every font) and the mutations; this walk is the narrow one the markup layer
/// speaks - identity, containment, geometry, caption - because an unspoken property is one an
/// apply can never erase (docs/userform-designer.md, the markup layer).
///
/// Some plumbing here mirrors the debug partial's (the item basis probe, the tolerant reads).
/// Duplicated for now rather than shared, because the debug side lives inside #if DEBUG and a
/// Release build must carry THIS: the markup tab is product surface. Unifying them is part of
/// finishing M2.
/// </summary>
internal static partial class FormDesignService
{
    /// <summary>The form's markup, or null with a reason when the component has no designer.</summary>
    public static string? MarkupOf(
        DispatchObject component,
        string module,
        out string? reason,
        ControlDefaults? defaults = null
    )
    {
        var spec = SpecOf(component, module, out reason, defaults);
        return spec is null ? null : FormMarkup.Print(spec);
    }

    /// <summary>
    /// The workbook a component lives in, by walking back up through its collection to the
    /// project - or null, which is the honest answer for a project never saved to disk. Two
    /// crossings, and the read behind it is cached by the file's own write time, so the cost of
    /// asking is paid once per save rather than once per projection.
    /// </summary>
    internal static string? WorkbookOf(DispatchObject component)
    {
        try
        {
            using var collection = component.GetObject("Collection");
            using var project = collection?.GetObject("Parent");
            // Through the one reader every caller shares: Word names a saved project's file by
            // its save-time temp, which is no baseline to read a form's design from.
            return project is null ? null : Engine.ProjectReader.FileNameOf(project);
        }

        catch
        {
            // A project with no file yet answers by throwing. That is a form with no saved
            // baseline, which is a state this walk already knows how to be.
            return null;
        }
    }

    /// <summary>
    /// The projection itself, in ONE walk: what the designer tab's two halves both ride. The
    /// markup text is Print of this and the visual renders this, so the document and the
    /// canvas cannot disagree about a form they were read from at different moments.
    /// </summary>
    public static FormSpec? SpecOf(
        DispatchObject component,
        string module,
        out string? reason,
        ControlDefaults? defaults = null
    )
    {
        reason = null;

        if (component.GetInt32("Type") != 3)
        {
            reason = $"{module} is not a UserForm";
            return null;
        }

        if (IsDesignerAccessBlocked(component))
        {
            reason = "Cannot read form design while the project or a UserForm is running.";
            return null;
        }

        DispatchObject? designer = null;

        try
        {
            designer = OpenDesigner(component);

            if (designer is null)
            {
                reason = $"{module} has no designer";
                return null;
            }

            var rows = new List<DesignRow>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // A control's FONT is inherited from the form rather than defaulted per kind, so the
            // walk compares against the form's own: a bare Label answers "MS Sans Serif" and every
            // control on a Tahoma form would otherwise print a FontName it never chose.
            // The SAVED baseline narrows what the walk asks each control - see ChangedProperties.
            // Only worth fetching when there is an inventory to compare against, because a walk
            // without one prints identity alone and would pay for an answer it cannot use.
            var saved = defaults is null ? null : Core.Forms.SavedDesign.For(WorkbookOf(component));

            var baseline = FormBaselineOf(component, designer);
            Walk(designer, null, string.Empty, rows, seen, 0, new WalkContext(defaults, baseline, saved, module));
            var controls = rows
                .Select(row => row.Spec)
                .ToList();

            // The form's own properties, from the component's Properties collection FIRST - the
            // native Properties window's slot, and the one the real surface paints; the designer
            // dispatch holds a copy that reads back happily without ever reaching the form frame
            // (measured 2026-08-14). Printed only when NOT the default, because the dialect's
            // rule is that an unspoken property is one an apply can never erase - so a document
            // without the line leaves a custom colour standing, and printing defaults on every
            // form would bury the real choices.
            var formBack = baseline.BackColor;
            var formFore = baseline.ForeColor;
            var properties = new List<PropertySpec>();

            if (formBack is { } backColor && backColor != DefaultFormBackColor)
            {
                properties.Add(
                    new PropertySpec(
                        "BackColor",
                        backColor.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        PropertyValueKind.Colour
                    )
                );
            }

            if (formFore is { } foreColor && foreColor != DefaultFormForeColor)
            {
                properties.Add(
                    new PropertySpec(
                        "ForeColor",
                        foreColor.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        PropertyValueKind.Colour
                    )
                );
            }

            var spec = new FormSpec(
                module,
                PropertyText(component, "Caption") ?? TryText(designer, "Caption"),
                PropertyNumber(component, "Width") ?? TryNumber(designer, "Width"),
                PropertyNumber(component, "Height") ?? TryNumber(designer, "Height"),
                properties,
                controls
            );

            lastWalkRows = rows;
            lastWalkFormBack = formBack;
            lastWalkFormFore = formFore;
            lastWalkFormInsideWidth = TryNumber(designer, "InsideWidth");
            lastWalkFormInsideHeight = TryNumber(designer, "InsideHeight");
            lastWalkFormPicture = PictureFaceOf(designer);
            lastWalkFingerprint = FingerprintOf(designer);
            return spec;
        }

        finally
        {
            designer?.Dispose();

            try
            {
                KeepDesignerDown(component);
            }

            catch
            { /* best-effort teardown */ }
        }
    }

    /*
     * The display half of the LAST SpecOf, for the publisher that calls SpecOf and then
     * needs the rows: one walk serves both, and threading a tuple through every SpecOf
     * caller for the one that wants more would put the message's needs into the markup's
     * signature. Host-thread only, read immediately after the call, like the out reason.
     */
    [ThreadStatic]
    internal static List<DesignRow>? lastWalkRows;
    [ThreadStatic]
    internal static int? lastWalkFormBack;
    [ThreadStatic]
    internal static int? lastWalkFormFore;
    [ThreadStatic]
    internal static double? lastWalkFormInsideWidth;
    [ThreadStatic]
    internal static double? lastWalkFormInsideHeight;
    [ThreadStatic]
    internal static PictureFace? lastWalkFormPicture;
    [ThreadStatic]
    internal static string? lastWalkFingerprint;

    internal static void ClearLastWalk()
    {
        lastWalkRows = null;
        lastWalkFormBack = null;
        lastWalkFormFore = null;
        lastWalkFormInsideWidth = null;
        lastWalkFormInsideHeight = null;
        lastWalkFormPicture = null;
        lastWalkFingerprint = null;
    }

    /// <summary>An OLE colour as CSS: system indexes through the live system palette, the
    /// rest as the BGR they are. The canvas paints what the machine would.</summary>
    internal static string OleColorToCss(int ole)
    {
        var colorRef = ColorRefOf(ole);
        return $"#{colorRef & 0xFF:x2}{(colorRef >> 8) & 0xFF:x2}{(colorRef >> 16) & 0xFF:x2}";
    }

    /// <summary>An OLE colour as plain 0x00bbggrr, system indexes resolved through the live
    /// palette. The one place that asks "what colour IS this, on this machine, now".</summary>
    internal static int ColorRefOf(int ole) => (ole & unchecked((int)0x80000000)) != 0 ? GetSysColor(ole & 0xFF) : ole;

    /// <summary>The same colour as 0x00rrggbb, which is the order everything outside GDI wants -
    /// GDI+'s background argument, and the RGB half of an ARGB.</summary>
    internal static int ColorRefToRgb(int ole)
    {
        var colorRef = ColorRefOf(ole);
        return ((colorRef & 0xFF) << 16) | (colorRef & 0xFF00) | ((colorRef >> 16) & 0xFF);
    }

    [LibraryImport("user32.dll")]
    private static partial int GetSysColor(int index);

    /// <summary>COLOR_BTNFACE and COLOR_BTNTEXT as OLE colours: what a fresh form carries.</summary>
    internal const int DefaultFormBackColor = unchecked((int)0x8000000F);
    private const int DefaultFormForeColor = unchecked((int)0x80000012);

    /// <summary>
    /// A CHEAP KEY for "has this form's design changed", for the one kind of edit the liveness
    /// funnel cannot see: one made outside this product, in the native designer underneath.
    ///
    /// Every mutation xlide makes re-projects the open tab, so the document and the canvas follow
    /// an api set, a panel edit and a canvas gesture. A native edit goes round all of that, and
    /// nothing in the object model announces one - a designer raises no event a code pane's
    /// revision counter is the equivalent of.
    ///
    /// So it is asked rather than announced, and the question has to be cheap enough to ask on
    /// the events that already fire. This reads NAME and the four bounds per control and nothing
    /// else: no fonts, no colours, no pictures, no containers walked twice. It therefore catches
    /// what a hand does in a designer - add, remove, rename, move, resize - and deliberately not
    /// a property nobody can change without one of those (a colour typed into the native
    /// Properties window is not caught, and that is a stated limit rather than an oversight).
    ///
    /// Null when the form cannot be read, which is not the same as "no controls": the caller must
    /// not treat a failed read as a change, or a form mid-teardown re-projects for ever.
    /// </summary>
    public static string? FingerprintOf(DispatchObject designer)
    {
        try
        {
            var key = new System.Text.StringBuilder();
            AppendFingerprint(designer, key, 0);
            return key.ToString();
        }

        catch (Exception why)
        {
            Log.Verbose($"designer: a form would not fingerprint ({why.Message.Trim()})");
            return null;
        }
    }

    private static void AppendFingerprint(DispatchObject container, System.Text.StringBuilder key, int depth)
    {
        if (depth > 8)
        {
            return;
        }

        using var controls = container.GetObject("Controls");

        if (controls is null)
        {
            return;
        }

        foreach (var control in ItemsOf(controls))
        {
            using (control)
            {
                key
                    .Append(TryText(control, "Name"))
                    .Append(' ')
                    .Append(TryNumber(control, "Left"))
                    .Append(',')
                    .Append(TryNumber(control, "Top"))
                    .Append(' ')
                    .Append(TryNumber(control, "Width"))
                    .Append('x')
                    .Append(TryNumber(control, "Height"))
                    .Append(';');

                // A container's children are part of its form's shape. Pages are walked through
                // their own collection, which is the only way to reach what sits on page two.
                if (control.GetDispId("Pages") != DispId.Unknown)
                {
                    using var pages = control.GetObject("Pages");

                    foreach (var page in pages is null ? [] : ItemsOf(pages))
                    {
                        using (page)
                        {
                            key
                                .Append(TryText(page, "Name"))
                                .Append(';');
                            AppendFingerprint(page, key, depth + 1);
                        }
                    }
                }

                else if (control.GetDispId("Controls") != DispId.Unknown)
                {
                    AppendFingerprint(control, key, depth + 1);
                }
            }
        }
    }

    /// <summary>
    /// The controls as the analyzer's implicit members: name plus the type completion resolves
    /// it as. The standard toolbox spells as MSForms - the model the analyzer promoted for
    /// exactly this (xlide_vscode#17) - and a type outside the table passes through raw, which
    /// upstream takes unchanged rather than guessing at. Null when the component is not a form
    /// or its designer cannot answer; an EMPTY array when the designer answered and holds
    /// nothing - the analyzer proves a member absent on a form only when the host vouched for
    /// the list, an empty one included (xlide_vscode#26), so folding "read it, empty" into
    /// null hid every unknown-member finding on a control-less form.
    /// </summary>
    private static readonly Lock ControlMembersCacheGate = new();
    private static readonly Dictionary<string, Xlide.Vbe.Core.Engine.EngineImplicitMember[]> ControlMembersCache = new(
        StringComparer.OrdinalIgnoreCase
    );

    internal static void InvalidateControlMembers(string? moduleName = null)
    {
        lock (ControlMembersCacheGate)
        {
            if (string.IsNullOrEmpty(moduleName))
            {
                ControlMembersCache.Clear();
                return;
            }

            var suffix = $"\0{moduleName}";
            var keys = ControlMembersCache.Keys
                .Where(k => k.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                .ToArray();

            foreach (var key in keys)
            {
                ControlMembersCache.Remove(key);
            }
        }
    }

    public static Xlide.Vbe.Core.Engine.EngineImplicitMember[]? ControlMembers(
        DispatchObject component,
        string? projectId = null
    )
    {
        if (component.GetInt32("Type") != 3)
        {
            return null;
        }

        var moduleName = TryText(component, "Name");
        var cacheKey = moduleName is { Length: > 0 } ? $"{projectId ?? string.Empty}\0{moduleName}" : null;

        if (cacheKey is not null)
        {
            lock (ControlMembersCacheGate)
            {
                if (ControlMembersCache.TryGetValue(cacheKey, out var cached))
                {
                    return cached;
                }
            }
        }

        if (NativeVbeActive || IsDesignerAccessBlocked(component))
        {
            return null;
        }

        /*
         * ONE FORM'S DESIGNER IS ONE FORM'S PROBLEM, and until 2026-09-02 it was the whole
         * project's. "Its designer cannot answer" is in this method's contract above and was
         * never implemented: the Designer read went out unguarded, so a form that refused it
         * threw straight through ProjectReader.Read's outer catch, which returns null for the
         * ENTIRE project. One form, and nothing in that workbook was analysed at all - the
         * pass logged "could not read the projects, pass abandoned" and the developer got a
         * VBE modal on opening the editor (the owner's screenshot: System Error &H80004002,
         * "No such interface supported", raised walking TestForm in his own workbook).
         *
         * Null is the designated answer for it, and it is NOT the same as the empty array:
         * empty means the designer answered and the form holds nothing, which is what lets
         * the analyzer prove a member absent (xlide_vscode#26). Unreadable vouches for
         * nothing, so the form simply contributes no implicit members and every other module
         * in the project analyses as it always did.
         */
        DispatchObject? designer = null;
        var touchedDesigner = false;

        try
        {
            touchedDesigner = true;
            designer = OpenDesigner(component);

            if (designer is null)
            {
                return null;
            }

            var rows = new List<DesignRow>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // Names and kinds only: the analyzer wants the members a form's code can reach, and
            // reading every control's whole property set to answer that would be a walk paid for
            // on every seed. TabStrip tabs are not UserForm members, so they are skipped too.
            Walk(
                designer,
                null,
                string.Empty,
                rows,
                seen,
                0,
                new WalkContext(null, default, IdentityOnly: true, IncludeTabs: false)
            );

            Xlide.Vbe.Core.Engine.EngineImplicitMember[] result =
            [
                .. rows.Select(
                    row => new Xlide.Vbe.Core.Engine.EngineImplicitMember(
                        row.Spec.Name,
                        IsToolboxType(row.Spec.Type) ? $"MSForms.{row.Spec.Type}" : row.Spec.Type
                    )
                )
            ];

            if (cacheKey is not null)
            {
                lock (ControlMembersCacheGate)
                {
                    ControlMembersCache[cacheKey] = result;
                }
            }

            return result;
        }

        catch (Exception ex)
        {
            Diagnostics.Log.Warn(
                $"seed: {moduleName}'s designer would not answer, "
                    + $"so it vouches for no controls ({ex.Message.Trim()})"
            );
            return null;
        }

        finally
        {
            designer?.Dispose();

            if (touchedDesigner)
            {
                try
                {
                    KeepDesignerDown(component);
                }

                catch (Exception putting)
                {
                    Diagnostics.Log.Warn(
                        $"seed: and its designer could not be put back down ({putting.GetType().Name})"
                    );
                }
            }
        }
    }

    /// <summary>
    /// Touching a Designer materialises its window, and a workbook saved while one existed
    /// RESTORES it on open - which is how the native Toolbox appeared floating over the
    /// surface the first time a saved form's project was walked (2026-08-13). The designer
    /// surface is the canvas milestone's; until it lands, a designer window this side wakes
    /// goes back down - and the TOOLBOX goes down WITH it, explicitly, because the editor
    /// raises it whenever a designer window stirs and does not always lower it when the
    /// window merely turns invisible. With the liveness hooks re-projecting on every
    /// mutation, that gap showed as "the native toolbox pane keeps showing" (the developer,
    /// 2026-08-13): each refresh stirred the designer, the Toolbox stood back up, and
    /// nothing put it away.
    /// </summary>
    /// <summary>
    /// The one form whose designer window is deliberately STANDING, or null.
    ///
    /// A run is aimed at the editor's active window, so the form being launched needs its native
    /// designer up until the posted Run action has read its target. Every put-down in the product
    /// therefore has to know about that one exception, and the only way to be sure every one of
    /// them does is to enforce it where they all end up: here.
    ///
    /// A session-level guard was tried first and covered seven call sites out of fourteen. The
    /// ones it missed - the apply's own path in AddInSession.FormDesigner.cs, the walk helpers in
    /// this file, the vocabulary read - are exactly the ones that fire during a run over a DIRTY
    /// designer, because that run applies and re-projects before it launches. The projection
    /// raced the posted Run and put the aimed window down 56ms after the command, and the form
    /// never stood (2026-08-17, measured off the window-event trace).
    /// </summary>
    internal static string? StandingForRun { get; set; }

    /// <summary>
    /// True while the developer has temporarily switched to the native VBE (#591). Prevents
    /// background designer reads and <see cref="KeepDesignerDown"/> from closing the developer's
    /// native UserForm designer window or hiding the native Toolbox.
    /// </summary>
    internal static bool NativeVbeActive { get; set; }

    /// <summary>
    /// <see cref="Environment.TickCount64"/> timestamp of the most recent Run/Step launch so
    /// background designer reads/walks honor the post-launch grace window (#563, #565).
    /// </summary>
    internal static long LastExecutionLaunchAt { get; set; }

    /// <summary>
    /// Centralized run-mode guard for all <c>VBComponent.Designer</c> and <c>DesignerWindow</c>
    /// access across the shim (#563, #565). Checks all open projects (failing closed on COM busy),
    /// any runtime <c>ThunderDFrame</c> window (including hidden modeless forms),
    /// <see cref="StandingForRun"/>, and post-launch grace.
    /// </summary>
    internal static bool IsDesignerAccessBlocked(DispatchObject? component = null, bool ignoreRecentLaunch = false) =>
        Core.Editor.DesignerRunGuard.ShouldBlockDesignerAccess(
            anyProjectExecuting: component is not null && AnyProjectExecutingOrBusy(component),
            runningFormVisible: DialogWatch.HasAnyRunningForm(),
            designerRunStanding: StandingForRun is { Length: > 0 },
            nowMs: Environment.TickCount64,
            lastExecutionLaunchMs: LastExecutionLaunchAt,
            ignoreRecentLaunch: ignoreRecentLaunch,
            lastRunningFormSeenMs: DialogWatch.LastRunningFormSeenAt
        );

    /// <summary>
    /// True when any open VBA project reachable from <paramref name="component"/> is executing
    /// (Mode != 2), or when VBE7 is busy and refuses the mode check (fail closed, #563/#565).
    /// </summary>
    private static bool AnyProjectExecutingOrBusy(DispatchObject component)
    {
        try
        {
            using var collection = component.GetObject("Collection");
            using var project = collection?.GetObject("Parent");

            if (project is null)
            {
                return true;
            }

            if (project.GetInt32("Mode") != 2)
            {
                return true;
            }

            using var vbe = project.GetObject("VBE");
            using var projects = vbe?.GetObject("VBProjects");

            if (projects is not null)
            {
                var count = projects.GetInt32("Count");

                for (var i = 1; i <= count; i++)
                {
                    try
                    {
                        using var other = projects.GetItem(i);

                        if (other is not null && other.GetInt32("Mode") != 2)
                        {
                            return true;
                        }
                    }

                    catch (COMException ex) when (!Core.Editor.DesignerRunGuard.IsComBusyHResult(ex.HResult))
                    {
                        // Ignore non-busy Mode errors on an unrelated add-in/extender project once
                        // the target component's own project verified Mode == 2 (#632).
                    }
                }
            }

            return false;
        }

        catch
        {
            // Fail closed: COM rejection during run/launch must never allow Designer teardown.
            return true;
        }
    }

    /// <summary>
    /// Returns the live MSForms designer for a UserForm component, materialising it through
    /// <c>DesignerWindow</c> when VBE tore down the hidden designer window during a prior run
    /// (activating the component's owning <c>VBProject</c> first if VBE switched active projects
    /// when a modeless form returned focus to another workbook). Callers must pair this with
    /// <see cref="KeepDesignerDown"/> in <c>finally</c>.
    /// </summary>
    internal static DispatchObject? OpenDesigner(DispatchObject component)
    {
        var designer = component.GetObject("Designer");

        if (designer is not null)
        {
            return designer;
        }

        if (component.GetInt32("Type") != 3 || IsDesignerAccessBlocked(component))
        {
            return null;
        }

        var name = TryText(component, "Name") ?? "?";

        try
        {
            using var window = component.CallObject("DesignerWindow");

            if (window is not null)
            {
                if (!window.GetBool("Visible"))
                {
                    window.SetBool("Visible", true);
                }

                return component.GetObject("Designer");
            }

            // VBE7 answers Nothing from DesignerWindow() when HasOpenDesigner is false and the
            // component's owning project is not VBE.ActiveVBProject (for example after a modeless
            // form closes and returns focus to Excel on a different workbook).
            using var collection = component.GetObject("Collection");
            using var ownerProject = collection?.GetObject("Parent");
            using var vbe = ownerProject?.GetObject("VBE");

            if (vbe is not null && ownerProject is not null)
            {
                using var previousActiveProject = vbe.GetObject("ActiveVBProject");
                var switchedActive = previousActiveProject is null
                    || Engine.ProjectReader.ComIdentityOf(previousActiveProject)
                        != Engine.ProjectReader.ComIdentityOf(ownerProject);

                if (switchedActive)
                {
                    vbe.SetObject("ActiveVBProject", ownerProject);
                }

                try
                {
                    using var retriedWindow = component.CallObject("DesignerWindow");

                    if (retriedWindow is not null)
                    {
                        if (!retriedWindow.GetBool("Visible"))
                        {
                            retriedWindow.SetBool("Visible", true);
                        }

                        designer = component.GetObject("Designer");
                        Log.Verbose(
                            $"designer: OpenDesigner({name}) activated owning project to reopen designer -> {(designer is not null ? "ok" : "null")}"
                        );
                        return designer;
                    }
                }

                finally
                {
                    if (switchedActive && previousActiveProject is not null)
                    {
                        try
                        {
                            vbe.SetObject("ActiveVBProject", previousActiveProject);
                        }

                        catch (Exception)
                        {
                            // Best-effort restore of the previous active project.
                        }
                    }
                }
            }

            return null;
        }

        catch (Exception ex)
        {
            Log.Verbose($"designer: OpenDesigner({name}) failed: {ex.GetType().Name}: {ex.Message.Trim()}");
            return null;
        }
    }

    internal static void KeepDesignerDown(DispatchObject component, bool force = false)
    {
        var putting = TryText(component, "Name") ?? "?";
        var standingForTarget = StandingForRun is { Length: > 0 } standing
            && string.Equals(putting, standing, StringComparison.OrdinalIgnoreCase);
        var blocked = IsDesignerAccessBlocked(component, ignoreRecentLaunch: true);

        if (!Core.Editor.DesignerRunGuard.ShouldKeepDesignerDown(NativeVbeActive, standingForTarget, blocked))
        {
            if (NativeVbeActive)
            {
                Log.Verbose($"designer: skipping KeepDesignerDown for {putting} in native VBE mode");
            }

            else if (standingForTarget)
            {
                Log.Verbose($"designer: {putting} stays up, a run is aimed at it");
            }

            else
            {
                Log.Verbose($"designer: skipping KeepDesignerDown for {putting} while a project or form is running");
            }

            return;
        }

        // Check HasOpenDesigner first so we never call DesignerWindow() on a form whose native
        // designer window is not open (calling DesignerWindow materialises it and raises Toolbox).
        if (!force)
        {
            var hasOpenDesigner = component.TryGetBool("HasOpenDesigner", out var isOpen) ? isOpen : (bool?)null;

            if (hasOpenDesigner == false)
            {
                return;
            }
        }

        var hidDesigner = false;

        try
        {
            using var window = component.CallObject("DesignerWindow");

            if (window is not null && window.GetBool("Visible"))
            {
                if (StandingForRun is { Length: > 0 } held)
                {
                    Log.Verbose($"designer: putting {putting} down (holding {held} up)");
                }

                else
                {
                    Log.Verbose($"designer: putting {putting} down");
                }

                window.SetBool("Visible", false);
                hidDesigner = true;
            }
        }

        catch
        {
            // A designer without a window has nothing to put down.
        }

        if (!hidDesigner && !force)
        {
            return;
        }

        try
        {
            // vbext_wt_Toolbox = 10 in the editor's window-type enumeration.
            using var vbe = component.GetObject("VBE");
            using var windows = vbe?.GetObject("Windows");

            if (windows is null)
            {
                return;
            }

            foreach (var toolWindow in ItemsOf(windows))
            {
                using (toolWindow)
                {
                    if (toolWindow.GetInt32("Type") == 10 && toolWindow.GetBool("Visible"))
                    {
                        toolWindow.SetBool("Visible", false);
                        NativeToolbox.NotePutDown();
                    }
                }
            }
        }

        catch
        {
            // A toolbox that will not answer is not one standing over the surface.
        }
    }

    private static bool IsToolboxType(string type) =>
        type is "Label"
            or "TextBox"
            or "ComboBox"
            or "ListBox"
            or "CheckBox"
            or "OptionButton"
            or "ToggleButton"
            or "Frame"
            or "CommandButton"
            or "TabStrip"
            or "MultiPage"
            or "Page"
            or "ScrollBar"
            or "SpinButton"
            or "Image";

    /// <summary>
    /// The walk knows each control's container because it is standing in it, so the narrow
    /// rows carry exact parents without a COM read per control. Recursion plus the dedupe
    /// makes flat and hierarchical collections the same world, as the debug walk's does.
    /// </summary>
    /// <summary>
    /// One control's row with what the CANVAS needs beside what the markup speaks: the spec
    /// (identity, containment, geometry, caption - the dialect), and the display truths the
    /// dialect deliberately does not (font, colours, and a container's REAL client area via
    /// InsideWidth/InsideHeight - the parity numbers, so the canvas derives its insets from
    /// the model instead of guessing them).
    /// </summary>
    internal sealed record DesignRow(
        ControlSpec Spec,
        double? InsideWidth,
        double? InsideHeight,
        string? FontName,
        double? FontSize,
        bool? FontBold,
        bool? FontItalic,
        int? BackColor,
        int? ForeColor,
        IReadOnlyList<string>? Tabs,
        /// <summary>Where this control sits in its container's TAB ORDER. Display truth rather
        /// than dialect: the markup does not print it, and the tab-order dialog reads it from
        /// here rather than walking the form a second time.</summary>
        int? TabIndex,
        /// <summary>Whether Tab actually STOPS here, which is not the same question as whether
        /// the control is in the order. A Label holds a place in the sequence with TabStop false,
        /// so Tab walks past it while its accelerator still moves focus to the control after it -
        /// and the tab-order dialog listed every row alike until it could tell the two apart
        /// (the owner, 2026-08-18: "should labels be in the tab order list?"). Null for a control
        /// that has no TabStop at all, which is how an Image answers.</summary>
        bool? TabStop,
        /// <summary>The control's picture as a data URI, and how it sits. Display truth of the
        /// purest kind: the dialect cannot speak a picture at all - it is binary in the form's
        /// .frx and MSForms does not remember where it came from - so it rides here or the
        /// canvas draws a box where the developer put an image.</summary>
        PictureFace? Picture = null,
        /// <summary>MSForms visual-parity surface attributes: BackStyle (0 transparent, 1 opaque),
        /// BorderStyle (0 none, 1 single), BorderColor (OLE_COLOR when BorderStyle=1),
        /// SpecialEffect (0 flat, 1 raised, 2 sunken, 3 etched, 6 bump), TextAlign (1 left, 2 center,
        /// 3 right), Alignment (0 left, 1 right for CheckBox/OptionButton), and design-time Value
        /// (checked/selected state for CheckBox/OptionButton/ToggleButton).</summary>
        int? BackStyle = null,
        int? BorderStyle = null,
        int? BorderColor = null,
        int? SpecialEffect = null,
        int? TextAlign = null,
        int? Alignment = null,
        bool? Checked = null,
        bool? Enabled = null,
        bool? WordWrap = null,
        string? Text = null,
        string? PasswordChar = null,
        bool? MultiLine = null,
        int? TabStyle = null,
        int? TabOrientation = null,
        bool? FontUnderline = null,
        bool? FontStrikethrough = null,
        int? Orientation = null,
        int? ShowDropButtonWhen = null,
        bool? MultiRow = null,
        string? Accelerator = null
    );

    /// <summary>
    /// A picture and its placement, as the canvas needs them. The two families of placement are
    /// both here because a control has one or the other, never both: a SURFACE picture (a form,
    /// an Image, a Frame, a Page) has a size mode, an alignment and a tiling flag, and a CAPTION
    /// picture (a button, a Label, a check box) has a position relative to its caption.
    /// </summary>
    internal sealed record PictureFace(string DataUri, int? SizeMode, int? Alignment, bool? Tiling, int? Position);

    /// <summary>
    /// What the walk needs beyond the controls themselves: the measured inventory it compares
    /// against to find CHANGED properties, and the form's own font, which is the baseline for a
    /// control's (a control inherits the form's font, so a bare instance's is the wrong
    /// question). IdentityOnly skips caption, geometry, fonts, colours, and picture reads, which
    /// is what the analyzer's member seed and ApplyMarkup's diff walk want.
    /// </summary>
    private readonly record struct WalkContext(
        ControlDefaults? Defaults,
        FormBaseline Form,
        Core.Forms.SavedDesign? Saved = null,
        string Module = "",
        bool IdentityOnly = false,
        bool IncludeTabs = true
    );

    private static DesignRow IdentityRow(string type, string name, string? parentName) =>
        new(
            new ControlSpec(type, name, null, null, null, null, null, parentName, []),
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            null
        );

    /// <summary>
    /// What a control INHERITS from the form, and therefore what its own values are compared
    /// against. Measured, not assumed: a Toggle freshly added to a form reads BackColor
    /// -2147483633 where a bare instance of the same coclass reads -2147483643, and its font is
    /// the form's Tahoma rather than the bare "MS Sans Serif" (2026-08-16). Comparing an
    /// inherited value against a bare one prints a choice nobody made, on every control.
    /// </summary>
    private readonly record struct FormBaseline(
        string? FontName,
        double? FontSize,
        bool? FontBold,
        bool? FontItalic,
        int? BackColor,
        int? ForeColor
    );

    private static FormBaseline FormBaselineOf(DispatchObject component, DispatchObject designer)
    {
        string? name = null;
        double? size = null;
        bool? bold = null;
        bool? italic = null;

        try
        {
            using var font = designer.GetDispId("Font") != DispId.Unknown ? designer.GetObject("Font") : null;

            if (font is not null)
            {
                name = TryText(font, "Name");
                size = TryNumber(font, "Size");
                bold = TryFlag(font, "Bold");
                italic = TryFlag(font, "Italic");
            }
        }

        catch
        {
            // A form whose font will not answer compares its controls against their own kinds.
        }

        return new FormBaseline(
            name,
            size,
            bold,
            italic,
            PropertyInt(component, "BackColor") ?? TryInt(designer, "BackColor"),
            PropertyInt(component, "ForeColor") ?? TryInt(designer, "ForeColor")
        );
    }

    /// <summary>
    /// `path` is the dotted chain of container names above this one - empty at the form,
    /// `Options` inside a Frame, `Wizard.Page1` on a page. It exists for the saved baseline,
    /// which is keyed that way because a workbook's storage nests the same way the form does;
    /// `parentName` stays the immediate parent, which is what the dialect prints.
    /// </summary>
    private static void Walk(
        DispatchObject container,
        string? parentName,
        string path,
        List<DesignRow> rows,
        HashSet<string> seen,
        int depth,
        WalkContext context
    )
    {
        if (depth > 8)
        {
            return;
        }

        using var controls = container.GetObject("Controls");

        if (controls is null)
        {
            return;
        }

        foreach (var control in ItemsOf(controls))
        {
            using (control)
            {
                var name = TryText(control, "Name");

                if (name is null)
                {
                    continue;
                }

                var where = path.Length == 0 ? name : $"{path}.{name}";

                if (seen.Add(name))
                {
                    string type;

                    try
                    {
                        type = FriendlyType(control.TypeName() ?? "Control");
                    }

                    catch
                    {
                        type = "Control";
                    }

                    rows.Add(
                        context.IdentityOnly
                            ? IdentityRow(type, name, parentName)
                            : RowOf(
                                control,
                                new ControlSpec(
                                    type,
                                    name,
                                    TryText(control, "Caption"),
                                    TryNumber(control, "Left"),
                                    TryNumber(control, "Top"),
                                    TryNumber(control, "Width"),
                                    TryNumber(control, "Height"),
                                    parentName,
                                    ChangedProperties(control, type, where, context)
                                ),
                                context
                            )
                    );
                }

                if (control.GetDispId("Pages") != DispId.Unknown)
                {
                    WalkPages(control, name, where, rows, seen, depth + 1, context);
                }

                else if (control.GetDispId("Tabs") != DispId.Unknown)
                {
                    if (context.IncludeTabs)
                    {
                        // A TabStrip: its tabs are rows, and it holds no controls of its own; what
                        // sits over its face belongs to the form.
                        WalkTabs(control, name, rows, seen, context);
                    }
                }

                else if (control.GetDispId("Controls") != DispId.Unknown)
                {
                    Walk(control, name, where, rows, seen, depth + 1, context);
                }
            }
        }
    }

    /*
     * WHAT THIS CONTROL HAS THAT AN UNTOUCHED ONE DOES NOT.
     *
     * The document had been carrying identity, containment, geometry and caption and nothing
     * else, so a colour set through the Properties panel lived only in the object model: absent
     * from the text, absent from the draft preview, outside the document's undo, and lost when a
     * Frame was copied between forms. The document calls itself the transaction log; this is the
     * first instalment of making that true of more than shape.
     *
     * COLOURS ONLY, and the measurement is why. The obvious baseline - a bare instance of the
     * same coclass, which ControlDefaults already measures - is the wrong one for a control that
     * has been SITED. Probed 2026-08-16 by adding a control to a real form and reading it back:
     *
     *     Frame.SpecialEffect      bare 0                 sited 3
     *     ToggleButton.BackColor   bare -2147483643       sited -2147483633
     *     any control's font       bare MS Sans Serif 8.25    sited Tahoma 8 (a Frame: 8.34)
     *
     * MSForms initialises a control differently when it joins a form, so a bare comparison prints
     * choices nobody made: on the fixture it put a font line under every control and a
     * SpecialEffect under the Frame. What a control INHERITS is comparable, because the form is
     * standing right there to be read - so BackColor and ForeColor are compared against the
     * form's own and print exactly when a developer has changed them.
     *
     * AND THE REST ARRIVES BY A THIRD ROAD, 2026-08-17, which neither of the two honest options
     * above is: the workbook Excel has ALREADY saved. MSForms persists only properties that
     * differ from the file format default and names them in a PropMask, so
     * Core.Forms.SavedDesign reads that list straight off the file - no export, nothing written,
     * and no probe control put on anybody's form.
     *
     * IT DOES NOT ANSWER THE QUESTION, IT NARROWS IT. A set bit means "differs from the FILE
     * FORMAT default", which is not "the developer chose this": every control on a Tahoma form
     * carries FontName because the file's default is MS Sans Serif, and every CheckBox,
     * OptionButton and ToggleButton carries BackColor whatever was done to it. So the mask is
     * used as a SHORT LIST of properties worth asking about, and each one still has to beat the
     * bare-coclass comparison to be printed. That is what keeps the file-format noise out, and it
     * is why reading fifty properties of every control on every projection is not necessary.
     */
    private static List<PropertySpec> ChangedProperties(
        DispatchObject control,
        string kind,
        string path,
        WalkContext context
    )
    {
        // A walk with no inventory is one that wants identity alone - the analyzer's member seed,
        // and the apply's own read of what is currently on the form.
        // The kind's own vocabulary, which is cached - `For` would rebuild a dictionary of forty
        // entries per control per walk to answer two questions about colour.
        if (context.Defaults is not { } defaults)
        {
            return [];
        }

        var vocabulary = defaults.Describe(kind);
        var lines = ColourDifferences(control, vocabulary, context.Form);

        if (context.Saved is { } saved && saved.Knows(context.Module))
        {
            foreach (var name in saved.ChangedOn(context.Module, path))
            {
                if (SavedNarrowing(control, vocabulary, name) is { } line)
                {
                    lines.Add(line);
                }
            }
        }

        return lines;
    }

    /// <summary>
    /// Properties the saved mask names that this walk deliberately does not take from it.
    /// The two colours have a BETTER comparison already - against what the form passes down as
    /// well as against the bare kind - and the fonts are inherited the same way, so both would be
    /// printed on every control of a form that is not MS Sans Serif. A picture is binary and
    /// rides its own face. The packed fields name many properties with one bit and cannot say
    /// which, so their members keep the comparison they have.
    /// </summary>
    private static readonly HashSet<string> NotFromTheSavedMask = new(StringComparer.OrdinalIgnoreCase)
    {
        "BackColor", "ForeColor", "Picture", "MouseIcon", "VariousPropertyBits", "BooleanProperties", "FontName",
        "FontHeight", "FontWeight", "FontEffects", "FontCharSet", "FontPitchAndFamily", "ParagraphAlign"
    };

    /// <summary>
    /// One property the saved file says is not the format's default, printed only if it also
    /// differs from what this KIND is born with. Answers null for everything else - a name this
    /// walk takes another way, a property the vocabulary does not offer or cannot write, one
    /// with no measured default to compare against, and one whose live value equals it.
    /// </summary>
    private static PropertySpec? SavedNarrowing(DispatchObject control, ControlDefaults.Vocabulary kind, string name)
    {
        if (NotFromTheSavedMask.Contains(name))
        {
            return null;
        }

        // The vocabulary has already dropped identity, geometry, caption, the runtime-only
        // members and anything object-valued, so a name it does not carry is a name the document
        // has no business printing.
        var known = kind.Properties.FirstOrDefault(
            one => string.Equals(one.Name, name, StringComparison.OrdinalIgnoreCase)
        );

        if (known is not { Settable: true, Default: { } born })
        {
            return null;
        }

        var (variant, display) = ReadQuietly(control, name);

        if (display is null || !ControlDefaults.Printable(variant) || display == born)
        {
            return null;
        }

        return new PropertySpec(name, display, KindOfValue(known, variant));
    }

    /// <summary>A property read that answers rather than throwing, because a control that will
    /// not discuss one of its own members is an answer this walk already knows how to take.</summary>
    private static (System.Runtime.InteropServices.VarEnum Variant, string? Display) ReadQuietly(
        DispatchObject control,
        string name
    )
    {
        try
        {
            return control.TryReadProperty(name, out var read)
                ? read
                : (System.Runtime.InteropServices.VarEnum.VT_EMPTY, null);
        }

        catch
        {
            return (System.Runtime.InteropServices.VarEnum.VT_EMPTY, null);
        }
    }

    /// <summary>How the dialect spells this value: a colour in hex, a flag as True/False, a
    /// number bare, everything else quoted.</summary>
    private static PropertyValueKind KindOfValue(
        ControlDefaults.Known known,
        System.Runtime.InteropServices.VarEnum variant
    ) =>
        known.Colour
            ? PropertyValueKind.Colour
            : variant == System.Runtime.InteropServices.VarEnum.VT_BOOL
                ? PropertyValueKind.Flag
                : variant == System.Runtime.InteropServices.VarEnum.VT_BSTR
                    ? PropertyValueKind.Text
                    : PropertyValueKind.Number;

    /// <summary>
    /// The two colours, against BOTH baselines - and it takes both, measured 2026-08-16. A Label
    /// or a Toggle inherits the FORM's button face; a TextBox, a ComboBox and a ListBox take the
    /// WINDOW colours from their own kind and keep them on any form. Comparing against the form
    /// alone printed `BackColor = &amp;H80000005&amp;` under every entry control on the fixture, and
    /// comparing against the kind alone printed one under every button.
    ///
    /// So a colour is the developer's only when it matches neither: not what this form passes
    /// down, and not what this kind is born with. A value that equals either is unspoken, which
    /// is the dialect's own rule for a property nobody changed.
    /// </summary>
    private static List<PropertySpec> ColourDifferences(
        DispatchObject control,
        ControlDefaults.Vocabulary kind,
        FormBaseline form
    )
    {
        var lines = new List<PropertySpec>();

        void Colour(string name, int? inherited)
        {
            if (TryInt(control, name) is not { } value || value == inherited)
            {
                return;
            }

            var bare = kind.Properties.FirstOrDefault(
                one => string.Equals(one.Name, name, StringComparison.OrdinalIgnoreCase)
            )?.Default;

            if (
                bare is not null
                    && int.TryParse(
                        bare,
                        System.Globalization.NumberStyles.Integer,
                        System.Globalization.CultureInfo.InvariantCulture,
                        out var born
                    )
                    && born == value
            )
            {
                return;
            }

            lines.Add(new PropertySpec(name, Text(value), PropertyValueKind.Colour));
        }

        Colour("BackColor", form.BackColor);
        Colour("ForeColor", form.ForeColor);
        return lines;
    }

    private static string Text(int value) => value.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The display truths, read tolerantly like everything else: a control without a
    /// Font is a row with null fonts, never a failure.</summary>
    private static DesignRow RowOf(DispatchObject control, ControlSpec spec, WalkContext context)
    {
        string? fontName = null;
        double? fontSize = null;
        bool? fontBold = null;
        bool? fontItalic = null;
        bool? fontUnderline = null;
        bool? fontStrikethrough = null;

        try
        {
            using var font = control.GetDispId("Font") != DispId.Unknown ? control.GetObject("Font") : null;

            if (font is not null)
            {
                fontName = TryText(font, "Name");
                fontSize = TryNumber(font, "Size");
                fontBold = TryFlag(font, "Bold");
                fontItalic = TryFlag(font, "Italic");
                fontUnderline = TryFlag(font, "Underline");
                fontStrikethrough = TryFlag(font, "Strikethrough");
            }
        }

        catch
        {
            // A control whose font will not answer renders in the form's own.
        }

        // A TabStrip's tabs are NOT controls - unlike a MultiPage's pages - so the canvas
        // cannot learn them from child rows. Their captions ride the row instead.
        List<string>? tabs = null;

        if (spec.Type == "TabStrip")
        {
            try
            {
                using var strip = control.GetDispId("Tabs") != DispId.Unknown ? control.GetObject("Tabs") : null;
                var count = strip?.GetInt32("Count") ?? 0;

                for (var index = 0; index < count; index++)
                {
                    using var tab = strip!.GetItem(index);
                    var caption = tab is null ? null : TryText(tab, "Caption");

                    if (caption is not null)
                    {
                        (tabs ??= []).Add(caption);
                    }
                }
            }

            catch
            {
                // A strip whose tabs will not answer renders as the bare box it was.
            }
        }

        var backStyle = CanHaveBackStyle(spec.Type) ? TryInt(control, "BackStyle") : null;
        var borderStyle = CanHaveBorder(spec.Type) ? TryInt(control, "BorderStyle") : null;
        var borderColor = borderStyle == 1 ? TryInt(control, "BorderColor") : null;
        var specialEffect = CanHaveSpecialEffect(spec.Type) ? TryInt(control, "SpecialEffect") : null;
        var textAlign = CanHaveTextAlign(spec.Type) ? TryInt(control, "TextAlign") : null;
        var alignment = spec.Type is "CheckBox" or "OptionButton" ? TryInt(control, "Alignment") : null;
        var isChecked = spec.Type is "CheckBox" or "OptionButton" or "ToggleButton" ? TryFlag(control, "Value") : null;
        var enabled = spec.Type is not "Tab" ? TryFlag(control, "Enabled") : null;
        var wordWrap = CanHaveWordWrap(spec.Type) ? TryFlag(control, "WordWrap") : null;
        var rawText = spec.Type is "TextBox" or "ComboBox" ? TryText(control, "Text") : null;
        var text = rawText is { Length: > 0 } ? rawText : null;
        var rawPass = spec.Type == "TextBox" ? TryText(control, "PasswordChar") : null;
        var passwordChar = rawPass is { Length: > 0 } ? rawPass : null;
        var multiLine = spec.Type == "TextBox" ? TryFlag(control, "MultiLine") : null;
        var tabStyle = spec.Type is "MultiPage" or "TabStrip" ? TryInt(control, "Style") : null;
        var tabOrientation = spec.Type is "MultiPage" or "TabStrip" ? TryInt(control, "TabOrientation") : null;
        var orientation = spec.Type is "ScrollBar" or "SpinButton" ? TryInt(control, "Orientation") : null;
        var showDropButtonWhen = spec.Type == "ComboBox" ? TryInt(control, "ShowDropButtonWhen") : null;
        var multiRow = spec.Type is "MultiPage" or "TabStrip" ? TryFlag(control, "MultiRow") : null;
        var rawAccel = CanHaveAccelerator(spec.Type) ? TryText(control, "Accelerator") : null;
        var accelerator = rawAccel is { Length: > 0 } ? rawAccel : null;

        return new DesignRow(
            spec,
            TryNumber(control, "InsideWidth"),
            TryNumber(control, "InsideHeight"),
            fontName,
            fontSize,
            fontBold,
            fontItalic,
            TryInt(control, "BackColor"),
            TryInt(control, "ForeColor"),
            tabs,
            TryInt(control, "TabIndex"),
            TryFlag(control, "TabStop"),
            CanCarryPicture(spec.Type) ? PictureFaceOf(control) : null,
            backStyle,
            borderStyle,
            borderColor,
            specialEffect,
            textAlign,
            alignment,
            isChecked,
            enabled == false ? false : null,
            wordWrap,
            text,
            passwordChar,
            multiLine == true ? true : null,
            tabStyle,
            tabOrientation,
            fontUnderline == true ? true : null,
            fontStrikethrough == true ? true : null,
            orientation,
            showDropButtonWhen,
            multiRow == true ? true : null,
            accelerator
        );
    }

    private static bool CanHaveAccelerator(string type) =>
        type is "Label"
            or "CommandButton"
            or "CheckBox"
            or "OptionButton"
            or "ToggleButton"
            or "Frame"
            or "Page"
            or "Tab";

    private static bool CanHaveWordWrap(string type) =>
        type is "Label" or "CommandButton" or "CheckBox" or "OptionButton" or "ToggleButton";

    private static bool CanHaveBackStyle(string type) =>
        type is "Label"
            or "CheckBox"
            or "OptionButton"
            or "ToggleButton"
            or "CommandButton"
            or "TextBox"
            or "ComboBox"
            or "Image";

    private static bool CanHaveBorder(string type) =>
        type is "Label" or "TextBox" or "ComboBox" or "ListBox" or "Frame" or "Image";

    private static bool CanHaveSpecialEffect(string type) =>
        type is "Label" or "TextBox" or "ComboBox" or "ListBox" or "Frame" or "Image";

    private static bool CanHaveTextAlign(string type) =>
        type is "Label" or "TextBox" or "ComboBox" or "CheckBox" or "OptionButton" or "ToggleButton" or "CommandButton";

    /// <summary>
    /// Which KINDS can hold a picture, asked before the control is - because asking the control
    /// costs two crossings and most controls on most forms cannot. A TextBox, a ComboBox, a
    /// ListBox, a ScrollBar, a SpinButton, a MultiPage and a TabStrip have no Picture at all.
    /// A type outside the toolbox is asked, because a third-party control might.
    /// </summary>
    /// <summary>The properties whose value is a picture, and which are therefore written from a
    /// FILE. Both panels, both write paths and the api all ask here, so there is one answer.</summary>
    internal static bool IsPictureSlot(string property) =>
        string.Equals(property, "Picture", StringComparison.OrdinalIgnoreCase)
            || string.Equals(property, "MouseIcon", StringComparison.OrdinalIgnoreCase);

    private static bool CanCarryPicture(string type) =>
        type is not ( "TextBox"
            or "ComboBox"
            or "ListBox"
            or "ScrollBar"
            or "SpinButton"
            or "MultiPage"
            or "TabStrip"
            or "Tab"
            or "RefEdit");

    /// <summary>
    /// The picture a control is wearing, or null - which is the answer for most controls, and
    /// the cheap one: an absent or empty Picture costs the read that found it out and nothing
    /// more. The placement properties are only asked once there is something to place.
    /// </summary>
    private static PictureFace? PictureFaceOf(DispatchObject control)
    {
        try
        {
            using var picture = PictureBytes.PictureOn(control, "Picture");

            if (picture is null || PictureBytes.DataUriOf(picture) is not { } uri)
            {
                return null;
            }

            return new PictureFace(
                uri,
                TryInt(control, "PictureSizeMode"),
                TryInt(control, "PictureAlignment"),
                TryFlag(control, "PictureTiling"),
                TryInt(control, "PicturePosition")
            );
        }

        catch
        {
            // A control whose picture will not answer draws the bounds it drew before.
            return null;
        }
    }

    /// <summary>
    /// A TabStrip's TABS as rows of their own, so the document can carry them.
    ///
    /// They are not controls - a tab holds nothing and has no geometry - but they are the only
    /// thing about a TabStrip a developer edits, and until 2026-08-16 the markup said nothing
    /// about them at all: the canvas drew two tabs and the document showed a bare line with
    /// nothing indented under it (the owner: "in the markdown, i dont see anything indented under
    /// the tab view"). A Tab line is shaped like a Page's, for the same reason - identity and a
    /// caption, nothing else to say.
    /// </summary>
    private static void WalkTabs(
        DispatchObject strip,
        string stripName,
        List<DesignRow> rows,
        HashSet<string> seen,
        WalkContext context
    )
    {
        using var tabs = strip.GetDispId("Tabs") != DispId.Unknown ? strip.GetObject("Tabs") : null;

        if (tabs is null || TryInt(tabs, "Count") is not { } count)
        {
            // A strip whose tabs will not answer keeps the bare line it had.
            return;
        }

        for (var index = 0; index < count; index++)
        {
            using var tab = tabs.GetItem(index);
            var name = tab is null ? null : TryText(tab, "Name");

            if (tab is null || name is null || !seen.Add($"{stripName}\0{name}"))
            {
                continue;
            }

            var rawTabAccel = TryText(tab, "Accelerator");
            rows.Add(
                context.IdentityOnly
                    ? IdentityRow("Tab", name, stripName)
                    : new DesignRow(
                        new ControlSpec("Tab", name, TryText(tab, "Caption"), null, null, null, null, stripName, []),
                        null,
                        null,
                        null,
                        null,
                        null,
                        null,
                        null,
                        null,
                        null,
                        null,
                        null,
                        Accelerator: rawTabAccel is { Length: > 0 } ? rawTabAccel : null
                    )
            );
        }
    }

    private static void WalkPages(
        DispatchObject multiPage,
        string multiPageName,
        string path,
        List<DesignRow> rows,
        HashSet<string> seen,
        int depth,
        WalkContext context
    )
    {
        if (depth > 8)
        {
            return;
        }

        using var pages = multiPage.GetObject("Pages");

        if (pages is null)
        {
            return;
        }

        foreach (var page in ItemsOf(pages))
        {
            using (page)
            {
                var name = TryText(page, "Name");

                if (name is null)
                {
                    continue;
                }

                var where = $"{path}.{name}";

                if (seen.Add($"{multiPageName}\0{name}"))
                {
                    rows.Add(
                        context.IdentityOnly
                            ? IdentityRow("Page", name, multiPageName)
                            : RowOf(
                                page,
                                new ControlSpec(
                                    "Page",
                                    name,
                                    TryText(page, "Caption"),
                                    null,
                                    null,
                                    null,
                                    null,
                                    multiPageName,
                                    ChangedProperties(page, "Page", where, context)
                                ),
                                context
                            )
                    );
                }

                Walk(page, name, where, rows, seen, depth + 1, context);
            }
        }
    }

    internal static bool? TryFlag(DispatchObject target, string name)
    {
        try
        {
            return target.TryGetBool(name, out var value) ? value : null;
        }

        catch
        {
            return null;
        }
    }

    /// <summary>
    /// A collection's items in order, whichever end it counts from. The forms runtime indexes
    /// from zero and the editor's own collections from one; probing the first item once decides,
    /// and a probe that fails both ways is an empty answer rather than an error.
    /// </summary>
    internal static IEnumerable<DispatchObject> ItemsOf(DispatchObject collection)
    {
        if (TryInt(collection, "Count") is not (> 0 and int count))
        {
            yield break;
        }

        var basis = 0;

        try
        {
            using var probe = collection.GetItem(0);

            if (probe is null)
            {
                basis = 1;
            }
        }

        catch
        {
            basis = 1;
        }

        for (var i = 0; i < count; i++)
        {
            DispatchObject? item = null;

            try
            {
                item = collection.GetItem(i + basis);
            }

            catch
            {
                // One unreadable item does not end the walk.
            }

            if (item is not null)
            {
                yield return item;
            }
        }
    }

    internal static string? TryText(DispatchObject target, string name)
    {
        try
        {
            return target.TryGetString(name, out var value) ? value : null;
        }

        catch
        {
            return null;
        }
    }

    internal static double? TryNumber(DispatchObject target, string name)
    {
        try
        {
            return target.TryGetDouble(name, out var value) ? value : null;
        }

        catch
        {
            return null;
        }
    }

    internal static int? TryInt(DispatchObject target, string name)
    {
        try
        {
            return target.TryGetInt32(name, out var value) ? value : null;
        }

        catch
        {
            return null;
        }
    }

    internal static double? PropertyNumber(DispatchObject component, string name)
    {
        try
        {
            using var properties = component.GetObject("Properties");
            using var row = properties?.CallObject("Item", name);
            return row is null ? null : TryNumber(row, "Value");
        }

        catch
        {
            return null;
        }
    }

    internal static string? PropertyText(DispatchObject component, string name)
    {
        try
        {
            using var properties = component.GetObject("Properties");
            using var row = properties?.CallObject("Item", name);
            return row is null ? null : TryText(row, "Value");
        }

        catch
        {
            return null;
        }
    }

    internal static int? PropertyInt(DispatchObject component, string name)
    {
        try
        {
            using var properties = component.GetObject("Properties");
            using var row = properties?.CallObject("Item", name);
            return row is null ? null : TryInt(row, "Value");
        }

        catch
        {
            return null;
        }
    }

    /// <summary>A control's toolbox kind, read off the live dispatch; "Control" when it
    /// will not answer.</summary>
    internal static string FriendlyTypeOf(DispatchObject control)
    {
        try
        {
            return FriendlyType(control.TypeName() ?? "Control");
        }

        catch
        {
            return "Control";
        }
    }

    /// <summary>
    /// The event a double-click writes, per toolbox kind - the native designer's own
    /// defaults: Change for the value-bearing kinds, Click for everything else, the form
    /// included.
    /// </summary>
    internal static string DefaultEventFor(string type) => type switch
    {
        "TextBox" or "ComboBox" or "ListBox" or "ScrollBar" or "SpinButton" or "MultiPage" or "TabStrip" => "Change",
        _ => "Click"
    };

    /// <summary>The toolbox name for an extender's internal interface, unknown names untouched.
    /// The ONE copy of this table: the debug walk read it from a second one until 2026-08-29,
    /// which is one place for the mapping to rot when MSForms grows a control.</summary>
    private static string FriendlyType(string raw) => raw switch
    {
        "ILabelControl" => "Label",
        "IMdcText" => "TextBox",
        "IMdcCombo" => "ComboBox",
        "IMdcList" => "ListBox",
        "IMdcCheckBox" => "CheckBox",
        "IMdcOptionButton" => "OptionButton",
        "IMdcToggleButton" => "ToggleButton",
        "IOptionFrame" => "Frame",
        "ICommandButton" => "CommandButton",
        "ITabStrip" => "TabStrip",
        "IMultiPage" => "MultiPage",
        "IPage" => "Page",
        "IScrollbar" or "IScrollBar" => "ScrollBar",
        "ISpinbutton" or "ISpinButton" => "SpinButton",
        "IImage" => "Image",
        _ => raw
    };

    // ------------------------------------------------------------------ the apply
    //
    // Moved here from the debug partial 2026-08-13, which is the unification the header above
    // promised: the markup tab's Ctrl+S is product surface and a Release build must carry it,
    // so the machinery the #if DEBUG routes shared could no longer live behind the #if. The
    // debug routes now call THESE, which is also what makes the api's applyMarkup and the
    // tab's apply the same operation by construction rather than by promise.

    /// <summary>How an apply ended: what landed, and why it stopped if it did. A parse
    /// refusal applies NOTHING; a stop partway reports exactly what landed first.</summary>
}
