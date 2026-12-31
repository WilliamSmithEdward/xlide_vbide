using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Runs the editor's own commands: running a procedure, stepping, breaking, toggling a breakpoint.
///
/// The editor exposes none of these on its object model. There is no Run method and no debugger
/// object. What it does expose is the command bars its menus are built from, and every menu item on
/// them can be executed. So this drives the editor exactly as the menu does, which means the editor
/// does the work in its own way and everything that depends on it keeps working.
///
/// Commands are found by identifier, never by caption. Captions are localised, so matching them
/// would work on one machine and silently do nothing on the next.
/// </summary>
internal static class VbeCommands
{
    /// <summary>
    /// Bars searched first, by their programmatic names, which are not localised the way captions
    /// are. Every command this drives sits on one of these, so the search almost never goes further.
    /// </summary>
    private static readonly string[] PreferredBars = ["Debug", "Edit"];

    /// <summary>
    /// Identifiers of the editor commands this drives.
    ///
    /// These are established by enumerating the editor's own menus, not taken from documentation.
    /// A `Describe` here used to be the instrument that did it, writing every identifier and
    /// caption to the log; <see cref="VbeMenus.Describe"/> superseded it and reports suppression
    /// as well as identity, and the `menus` debug route serves the same reading over the door.
    /// Re-read them there if a host build ever disagrees with the values below.
    /// </summary>
    public static class Command
    {
        public const int Run = 186;
        public const int Break = 189;
        public const int Reset = 228;

        /// <summary>
        /// Design Mode, the Run menu's one item that was not already a button. Measured off a
        /// running editor on 2026-08-09, the day the Run menu was retired; a toggle, so pressing
        /// it twice is where it started.
        /// </summary>
        public const int DesignMode = 212;
        public const int ToggleBreakpoint = 51;
        public const int StepInto = 188;
        public const int StepOver = 194;
        public const int StepOut = 2559;
        public const int RunToCursor = 1811;
        public const int Compile = 578;
        public const int SetNextStatement = 1812;
        public const int ShowNextStatement = 1813;
        public const int QuickWatch = 229;
        public const int AddWatch = 1820;
        public const int EditWatch = 940;
        public const int DeleteWatch = 1083;
        public const int CallStack = 620;
        public const int Save = 3;
        public const int ObjectBrowser = 473;
        public const int Undo = 128;
        public const int Redo = 129;
        public const int Find = 141;
        public const int Replace = 313;
        public const int ClearAllBreakpoints = 579;
        public const int ImmediateWindow = 2554;
        public const int LocalsWindow = 2555;
        public const int ProjectExplorer = 2557;
        public const int PropertiesWindow = 222;
        public const int References = 942;
        public const int ProjectProperties = 2578;
        public const int Options = 522;
    }

    /// <summary>
    /// Whether a command must run through the session's own command path rather than being executed
    /// where it was found. Toggling a breakpoint is bookkeeping as well as a command, and running,
    /// stepping and saving need the developer's edits and caret to reach the editor first. A menu
    /// item that executes one of these directly does the command and skips all of that, which is
    /// exactly how an invisible breakpoint was set once before.
    /// </summary>
    public static bool RoutesThroughSession(int id) =>
        id is Command.Run
            or Command.Break
            or Command.Reset
            or Command.DesignMode
            or Command.ToggleBreakpoint
            or Command.StepInto
            or Command.StepOver
            or Command.StepOut
            or Command.RunToCursor
            or Command.Compile
            or Command.SetNextStatement
            or Command.ShowNextStatement
            or Command.CallStack
            or Command.QuickWatch
            or Command.AddWatch
            or Command.EditWatch
            or Command.Save;

    /// <summary>
    /// What became of a command. Most callers want <see cref="CommandRun.Ran"/> and nothing else,
    /// but a script driving the editor through the xlide api needs the rest: "this host has no
    /// such command" and "the item was greyed" are different answers, and a caller handed only
    /// false cannot tell them apart, nor tell either from an exception.
    /// </summary>
    public readonly record struct CommandRun(bool Ran, string Detail)
    {
        public static CommandRun Ok(string detail = "executed") => new(true, detail);

        public static CommandRun No(string detail) => new(false, detail);
    }

    /// <summary>
    /// One place a command is offered: the bar it sits on, whether that bar is on screen, and
    /// what that copy of the control says about itself.
    ///
    /// A command is almost never in one place. Reset is on the menu bar, on two toolbars and on
    /// three context menus, and this product hides every toolbar the editor came with - so the
    /// copy a lookup lands on first is one nobody can see. Which copy answered is the difference
    /// between "the editor will not do this" and "the copy we asked cannot".
    /// </summary>
    public readonly record struct CommandPlace(string Bar, bool BarVisible, bool Enabled, int State);

    /// <summary>A toggle control that is pressed, as Office numbers button states.</summary>
    public const int ButtonDown = -1;

    /// <summary>
    /// Executes a command by identifier.
    /// </summary>
    /// <returns>Whether it ran, and when it did not, why not.</returns>
    public static CommandRun Execute(DispatchObject editor, int commandId)
    {
        ArgumentNullException.ThrowIfNull(editor);

        try
        {
            using var bars = editor.GetObject("CommandBars");

            if (bars is null)
            {
                Log.Warn("command: the editor exposed no command bars");
                return CommandRun.No("the editor exposed no command bars");
            }

            // The bars are walked rather than searched.
            //
            // The collection has a search of its own, and it does not find any of these. It looks
            // only at the top level of each bar unless told otherwise, and every command here is a
            // menu item, which is one level further in. It also returned nothing rather than
            // failing, so using it looked exactly like a host that has no Run command.
            //
            // AND THE WALK LOOKS FOR ONE THAT CAN RUN, not merely for one that exists. It used to
            // take whichever copy it met first and report that copy's `Enabled` as the editor's
            // answer. Every bar this searches first is HIDDEN here - the surface replaces the
            // editor's chrome - so a greyed answer could be coming from a toolbar nobody has
            // shown, while the same command sits enabled on the menu bar a pass later. That is
            // the reading issue #9 rests on, and a refusal that cannot say which copy it came
            // from cannot be told from one that is real.
            using var search = new Search(commandId);
            FindRunnable(bars, search);

            using var control = search.TakeRunnable();

            if (control is null)
            {
                if (search.Found == 0)
                {
                    Log.Info($"command: {commandId} is not present in this host");
                    return CommandRun.No("not present in this host");
                }

                // A command that cannot run right now is not a failure worth reporting as one:
                // Break is disabled unless something is running, and Reset unless something is
                // stopped. The wording opens with the same phrase it always did, because callers
                // match on it; what follows is the evidence that it was every copy and not one.
                Log.Info(
                    $"command: {commandId} is currently disabled on all {search.Found} "
                        + $"control(s) that carry it ({search.Where})"
                );
                return CommandRun.No(
                    $"currently disabled - all {search.Found} control(s) " + $"carrying it are greyed ({search.Where})"
                );
            }

            control.Invoke("Execute");
            Log.Info(
                $"command: {commandId} executed from '{search.RunnableBar}'"
                    + (search.Skipped > 0 ? $", after {search.Skipped} greyed copy(s)" : string.Empty)
            );
            return CommandRun.Ok(
                search.Skipped > 0
                    ? $"executed from '{search.RunnableBar}', past {search.Skipped} greyed copy(s)"
                    : "executed"
            );
        }

        catch (Exception ex)
        {
            Log.Error($"command: {commandId} could not be executed", ex);
            return CommandRun.No($"raised {ex.GetType().Name}");
        }
    }

    /// <summary>
    /// Executes VBE7's built-in <c>Delete Watch</c> command on the <c>Watch Window</c> command bar
    /// once the target row has been selected in the ghost Watches list (#636).
    /// </summary>
    public static CommandRun ExecuteDeleteWatch(DispatchObject editor, nint watchGhostPalette = 0)
    {
        ArgumentNullException.ThrowIfNull(editor);

        try
        {
            // VBE7 only enables Delete Watch (id 1083) while the floating Watches VbaWindow holds
            // Win32 keyboard focus on the VBE UI thread. The ghost palette sits at (-20000, -20000)
            // with alpha 0, so focusing it produces zero visible UI change and the caller restores
            // ActiveCodePane and WebView2 focus immediately afterward.
            nint focusTarget = 0;

            if (watchGhostPalette != 0 && Interop.Win32.IsWindow(watchGhostPalette))
            {
                // VbaWindow itself is VBE7's Watches tree-list window; do not descend further
                // into VbaWindow's own ScrollBar child control.
                var innerVba = Interop.Win32.FindWindowEx(watchGhostPalette, 0, "VbaWindow", null);
                focusTarget = innerVba != 0 ? innerVba : watchGhostPalette;
            }

            try
            {
                using var windows = editor.GetObject("Windows");
                var winCount = windows?.GetInt32("Count") ?? 0;

                for (var w = 1; w <= winCount; w++)
                {
                    using var win = windows!.GetItem(w);

                    if (win is not null && win.GetInt32("Type") == 3)
                    {
                        win.Invoke("SetFocus");
                        break;
                    }
                }
            }

            catch
            {
                // Proceed to Win32 focus + command bar lookup below.
            }

            if (focusTarget != 0)
            {
                _ = Interop.Win32.SetFocus(focusTarget);
            }

            using var bars = editor.GetObject("CommandBars");

            if (bars is not null)
            {
                var barCount = bars.GetInt32("Count");

                for (var i = 1; i <= barCount; i++)
                {
                    using var bar = bars.GetItem(i);

                    if (
                        bar is null
                            || !string.Equals(bar.GetString("Name"), "Watch Window", StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        continue;
                    }

                    using var controls = bar.GetObject("Controls");
                    var controlCount = controls?.GetInt32("Count") ?? 0;
                    var sawAddWatch = false;

                    for (var c = 1; c <= controlCount; c++)
                    {
                        using var control = controls!.GetItem(c);

                        if (control is null)
                        {
                            continue;
                        }

                        int id;

                        try
                        {
                            id = control.GetInt32("Id");
                        }

                        catch
                        {
                            continue;
                        }

                        bool enabled;

                        try
                        {
                            enabled = control.GetBool("Enabled");
                        }

                        catch
                        {
                            enabled = false;
                        }

                        var caption = string.Empty;

                        try
                        {
                            caption = control.GetString("Caption") ?? string.Empty;
                        }

                        catch { }

                        Log.Verbose($"watch bar[{c}]: id={id} enabled={enabled} caption='{caption}'");

                        // On VBE7's Watch Window context menu, Cut (21), Copy (19), and Paste (22)
                        // precede Edit Watch (940), Add Watch (1820), and Delete Watch (1083).
                        if (id == Command.AddWatch)
                        {
                            sawAddWatch = true;
                            continue;
                        }

                        if (id != Command.DeleteWatch && !sawAddWatch)
                        {
                            continue;
                        }

                        sawAddWatch = false;

                        if (enabled)
                        {
                            control.Invoke("Execute");
                            Log.Info($"command: Delete Watch (id={id}) executed from 'Watch Window'");
                            return CommandRun.Ok($"executed Delete Watch (id={id})");
                        }
                    }
                }
            }

            if (focusTarget != 0)
            {
                Interop.Win32.PostMessage(focusTarget, 0x0100, 0x2E, 0);
                Interop.Win32.PostMessage(focusTarget, 0x0101, 0x2E, 0);
                Log.Info($"command: Delete Watch posted VK_DELETE to {focusTarget:X}");
                return CommandRun.Ok("posted VK_DELETE to Watches list");
            }

            return CommandRun.No("Delete Watch control was not runnable");
        }

        catch (Exception ex)
        {
            Log.Error("command: Delete Watch could not be executed", ex);
            return CommandRun.No($"raised {ex.GetType().Name}");
        }
    }

    /// <summary>
    /// Every control that carries a command, with the bar it is on and what it reports.
    ///
    /// Debug only, through the api, and the companion of <see cref="VbeMenus.Describe"/>: that
    /// one reads the menu bar, this one reads everywhere else as well. A greyed command with no
    /// visible cause is unreadable without it, because the answer depends on WHICH copy replied.
    /// </summary>
    public static CommandPlace[] Places(DispatchObject editor, int commandId)
    {
        ArgumentNullException.ThrowIfNull(editor);

        using var bars = editor.GetObject("CommandBars");

        if (bars is null)
        {
            return [];
        }

        using var search = new Search(commandId) { KeepLooking = true };
        FindRunnable(bars, search);
        return [.. search.Places];
    }

    /// <summary>
    /// What a walk of the bars has learned so far: how many copies of the command it met, where
    /// they were, and the first one that could actually run.
    /// </summary>
    private sealed class Search(int commandId) : IDisposable
    {
        public int CommandId { get; } = commandId;

        /// <summary>Whether to carry on after finding a runnable copy, for the reading routes.</summary>
        public bool KeepLooking { get; init; }

        /// <summary>Stop at the first copy found, enabled or not - for reading a toggle's state.</summary>
        public bool StopAtFirst { get; init; }
        public int Found { get; set; }
        public int Skipped { get; set; }
        public DispatchObject? Runnable { get; set; }
        public string? RunnableBar { get; set; }
        public List<CommandPlace> Places { get; } = [];
        public bool Done => StopAtFirst ? Found > 0 : Runnable is not null && !KeepLooking;

        /// <summary>Transfers ownership of the runnable control out of this search.</summary>
        public DispatchObject? TakeRunnable()
        {
            var taken = Runnable;
            Runnable = null;
            return taken;
        }

        public void Dispose()
        {
            Runnable?.Dispose();
            Runnable = null;
        }

        /// <summary>The bars the copies were found on, for a refusal that has to be believable.</summary>
        public string Where =>
            string.Join(", ", Places.Select(place => $"{place.Bar}{(place.BarVisible ? string.Empty : " [hidden]")}"));
    }

    /// <summary>
    /// Whether the HOST is in design mode - Excel's, not the editor's idea of design.
    ///
    /// Two very different states read as "design" from the project's own Mode: nothing is running,
    /// and the host will not RUN anything. In the second, Reset, Break and Step Out are all greyed
    /// and the way back is this same toggle, so a developer who pressed it by accident sees every
    /// debug command refuse and nothing saying why. Pressing it while stopped also discards the
    /// break, silently.
    /// </summary>
    public static bool HostIsInDesignMode(DispatchObject editor)
    {
        ArgumentNullException.ThrowIfNull(editor);

        try
        {
            using var bars = editor.GetObject("CommandBars");

            if (bars is null)
            {
                return false;
            }

            // The first copy is enough: they all carry the host's one answer, measured -1 on all
            // three bars that offer it the moment design mode goes on, and 0 on all three the
            // moment it goes off. A full walk here would run on every refusal.
            using var search = new Search(Command.DesignMode) { StopAtFirst = true };
            FindRunnable(bars, search);
            return search.Places.Count > 0 && search.Places[0].State == ButtonDown;
        }

        catch (Exception ex)
        {
            Log.Info($"design mode: the host would not say ({ex.GetType().Name})");
            return false;
        }
    }

    /// <summary>Walks the bars for a command, likeliest first, until one that can run is found.</summary>
    private static void FindRunnable(DispatchObject bars, Search search)
    {
        var count = bars.GetInt32("Count");

        // Two passes: the bars that carry these commands, then everything else. The first pass
        // almost always answers, and the second means a host that arranges its menus differently
        // still works rather than silently doing nothing.
        for (
            var pass = 0;
            pass < 2 && !search.Done;
            pass++
        )
        {
            for (var i = 1; i <= count && !search.Done; i++)
            {
                using var bar = bars.GetItem(i);

                if (bar is null)
                {
                    continue;
                }

                var name = bar.GetString("Name") ?? $"bar {i}";
                var preferred = Array.IndexOf(PreferredBars, name) >= 0;

                if (preferred != (pass == 0))
                {
                    continue;
                }

                bool visible;

                try
                {
                    visible = bar.GetBool("Visible");
                }

                catch (Exception)
                {
                    visible = false;
                }

                FindOn(bar, name, visible, search);
            }
        }
    }

    /// <summary>
    /// Finds a command's controls on a bar, descending into its menus.
    ///
    /// The descent is what lets commands that live only inside a menu (References, Project
    /// Properties) be found at all. It is only sound for identifiers that are unique across the
    /// menus: several are shared by unrelated items, and looking one of those up would find
    /// whichever came first. Everything in <see cref="Command"/> is unique; menu replication,
    /// which cannot make that promise, addresses by position instead.
    /// </summary>
    private static void FindOn(DispatchObject bar, string barName, bool barVisible, Search search, int depth = 0)
    {
        const int popupControl = 10;
        const int deepestMenu = 3;

        using var controls = bar.GetObject("Controls");
        var count = controls?.GetInt32("Count") ?? 0;

        for (var i = 1; i <= count && !search.Done; i++)
        {
            var control = controls!.GetItem(i);

            if (control is null)
            {
                continue;
            }

            var handedOff = false;

            try
            {
                if (control.GetInt32("Id") == search.CommandId)
                {
                    bool enabled;

                    try
                    {
                        enabled = control.GetBool("Enabled");
                    }

                    catch (Exception)
                    {
                        // A copy that will not say is not a copy to press. Counted as a place so the
                        // refusal still names it, never taken as the answer.
                        enabled = false;
                    }

                    int state;

                    try
                    {
                        state = control.GetInt32("State");
                    }

                    catch (Exception)
                    {
                        state = 0;
                    }

                    search.Found++;
                    search.Places.Add(new CommandPlace(barName, barVisible, enabled, state));

                    if (enabled && search.Runnable is null)
                    {
                        search.Runnable = control;
                        search.RunnableBar = barName;
                        handedOff = true;
                        continue;
                    }

                    if (!enabled)
                    {
                        search.Skipped++;
                    }

                    continue;
                }

                if (depth < deepestMenu)
                {
                    int controlType;

                    try
                    {
                        controlType = control.GetInt32("Type");
                    }

                    catch (Exception)
                    {
                        controlType = 0;
                    }

                    if (controlType == popupControl)
                    {
                        FindOn(control, barName, barVisible, search, depth + 1);
                    }
                }
            }

            finally
            {
                if (!handedOff)
                {
                    control.Dispose();
                }
            }
        }
    }

    /// <summary>
    /// The editor command a toolbar name means, or zero when it is not one of ours.
    ///
    /// Names rather than numbers cross the boundary, so the page never has to know the host's
    /// identifiers and a host that numbers them differently changes nothing on the far side.
    /// </summary>
    public static int ForName(string name) => name switch
    {
        "save" => Command.Save,
        "objectBrowser" => Command.ObjectBrowser,
        "run" => Command.Run,
        "break" => Command.Break,
        "reset" => Command.Reset,
        "designMode" => Command.DesignMode,
        "stepInto" => Command.StepInto,
        "stepOver" => Command.StepOver,
        "stepOut" => Command.StepOut,
        "runToCursor" => Command.RunToCursor,
        "compile" => Command.Compile,
        "setNextStatement" => Command.SetNextStatement,
        "showNextStatement" => Command.ShowNextStatement,
        "toggleBreakpoint" => Command.ToggleBreakpoint,
        "quickWatch" => Command.QuickWatch,
        "addWatch" => Command.AddWatch,
        "addWatchAtCursor" => Command.AddWatch,
        "editWatch" => Command.EditWatch,
        "callStack" => Command.CallStack,
        // No goToDefinition or lastPosition: navigating code is the surface's now, and the two
        // host commands they used to reach are gone with them (2026-08-06).
        "clearAllBreakpoints" => Command.ClearAllBreakpoints,
        "references" => Command.References,
        "projectProperties" => Command.ProjectProperties,
        "nativeVbeOptions" => Command.Options,
        _ => 0
    };

    /// <summary>
    /// The surface command a keystroke means, or null when the surface does not own that key.
    ///
    /// These are keys that would otherwise be taken before the page could see them. F1 is the
    /// host's help, and Ctrl+PageDown belongs to the browser, which treats it as its own tab
    /// switching and swallows it whole; the only way the page's tabs can have the key is to claim
    /// it here and say what it meant.
    /// </summary>
    public static string? SurfaceCommandForKey(uint virtualKey, bool shift, bool control) => virtualKey switch
    {
        VirtualKey.F1 when !shift && !control => "editor.action.quickCommand",
        // Closing a tab is the PAGE's decision, because the page is what has tabs. The host used
        // to decide here, closing whatever module it believed was shown, and with two workbooks
        // open its belief drifted: it held a null module and a project from the other workbook,
        // so the key was claimed and nothing closed (the developer, 2026-08-07).
        VirtualKey.W when control && !shift => "xlide.tab.close",
        VirtualKey.F4 when control && !shift => "xlide.tab.close",
        VirtualKey.PageDown when control && !shift => "xlide.tab.next",
        VirtualKey.PageUp when control && !shift => "xlide.tab.previous",
        // The native editor's window keys, answered by the panes that replaced those windows:
        // Ctrl+G the Immediate window, Ctrl+R the Project Explorer, F4 the Properties window.
        // Claimed here rather than bound in the page so they work from any pane, as they do
        // natively, and so the browser's Go to Line never answers Ctrl+G (the owner, 2026-10-09).
        VirtualKey.G when control && !shift => "xlide.panel.immediate",
        VirtualKey.R when control && !shift => "xlide.panel.explorer",
        VirtualKey.F4 when !control && !shift => "xlide.panel.properties",
        _ => null
    };

    /// <summary>
    /// The editor command a keystroke means, or zero when the editor does not own that key.
    ///
    /// These are the editor's own shortcuts, and they are claimed because the surface covers the
    /// pane the editor would otherwise have received them through. A developer who presses F5
    /// expects the procedure to run, and it stopping working is not a trade anyone agreed to.
    ///
    /// Only keys the editor owns are taken. Everything else, including every editing key and every
    /// shortcut the surface itself defines, is left for the document.
    /// </summary>
    public static int ForKey(uint virtualKey, bool shift, bool control)
    {
        return virtualKey switch
        {
            // Shift+F2 and Ctrl+Shift+F2 are NOT claimed. They were the host's navigation pair
            // until the surface grew its own (2026-08-06), and the surface's knows more: it
            // crosses modules, resolves members reached through a receiver, and reads the text as
            // typed rather than as last written back. Claiming a key here takes it before the
            // page can see it, so the keys are left alone and the surface binds them. Plain F2 is
            // the Object Browser, as it always was.
            VirtualKey.F2 when shift => 0,
            VirtualKey.F2 => Command.ObjectBrowser,
            VirtualKey.F5 when control => Command.Break,
            VirtualKey.F5 when shift => Command.Reset,
            VirtualKey.F5 => Command.Run,
            // The combined modifiers come first: Ctrl+Shift+F8 matched the Ctrl arm and ran to
            // the cursor instead of stepping out (issue #83).
            VirtualKey.F8 when control && shift => Command.StepOut,
            VirtualKey.F8 when control => Command.RunToCursor,
            VirtualKey.F8 when shift => Command.StepOver,
            VirtualKey.F8 => Command.StepInto,
            VirtualKey.F9 when control && shift => Command.ClearAllBreakpoints,
            VirtualKey.F9 when control => Command.SetNextStatement,
            VirtualKey.F9 when shift => Command.QuickWatch,
            VirtualKey.F9 => Command.ToggleBreakpoint,
            // Saving belongs to the host: the workbook is what gets written, not the module.
            VirtualKey.S when control => Command.Save,
            // The Call Stack is the one native window this product still opens as the editor's
            // own, so its key goes to the editor's command (greyed outside break mode, which the
            // refusal says in words).
            VirtualKey.L when control && !shift => Command.CallStack,
            // Compile has no key in the native editor at all, which is the request (#255).
            // C for Compile, the owner's choice over the build key of other editors
            // (2026-12-05); nothing in the native editor or the surface used it. Plain Ctrl+C
            // is the arm that must never be taken, hence shift spelled out.
            VirtualKey.C when control && shift => Command.Compile,
            _ => 0
        };
    }
}

/// <summary>The few virtual key codes this needs, so the numbers do not appear bare in a switch.</summary>
internal static class VirtualKey
{
    public const uint F1 = 0x70;
    public const uint F2 = 0x71;
    public const uint F4 = 0x73;
    public const uint F5 = 0x74;
    public const uint F8 = 0x77;
    public const uint F9 = 0x78;
    public const uint PageUp = 0x21;
    public const uint PageDown = 0x22;
    public const uint C = 0x43;
    public const uint G = 0x47;
    public const uint L = 0x4C;
    public const uint R = 0x52;
    public const uint S = 0x53;
    public const uint W = 0x57;
}
