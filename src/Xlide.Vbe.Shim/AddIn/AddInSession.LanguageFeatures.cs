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
    private const string NativeImmediateOpenRefusal =
        "The native Immediate window is open. Close it to evaluate here, or type directly in the native Immediate window.";

    /// <summary>
    /// Evaluates a line in the Immediate window and RETURNS its verdict.
    ///
    /// It used to return nothing, showing the result on the page and telling the caller only that
    /// it had run. So the debug route could report that an evaluation had been asked for and never
    /// what it came to, and the Immediate window ended up with a route nothing could assert on.
    /// </summary>
    private ImmediateEvaluator.Result EvaluateImmediate(string line, ImmediateTicket ticket, ImmediateCaller caller)
    {
        var silent = caller is ImmediateCaller.Locals or ImmediateCaller.Hover;
        var autoDismissNotices = caller != ImmediateCaller.Panel;
        /*
         * A LINE UNDER A LINE STILL RUNNING is taken, in the stopped scope only.
         *
         * A line that calls into the developer's code - `Runner.Walk` - stops at their breakpoint
         * with its scratch procedure's Application.Run suspended beneath the stop, and this flag
         * still set. The editor's own Immediate window evaluates the next line there, in the
         * stopped procedure's scope, and the paused path IS that window: it types the line into
         * it and writes no module, so it cannot meet the scratch module the suspended line owns.
         * Refused as "already in progress" until 2026-09-22. What is still refused is a second
         * scratch procedure above a suspended one, which is what the flag is for, and a second
         * paused line inside the first, which the reader refuses itself.
         *
         * The nested line leaves the flag alone. It belongs to the suspended line, and the
         * explorer watch stands down on it for as long as that line's scratch module stands.
         */
        var nested = _immediateEvaluationBusy;

        if (nested)
        {
            Log.Info("immediate: a line is still running beneath this one; only the stopped scope is open");
        }

        else
        {
            _immediateEvaluationBusy = true;
        }

        try
        {
            ImmediateEvaluator.Result result;

            try
            {
                if (!nested && !silent && !_inBreak)
                {
                    PrepareNativeImmediateBeforeExecution();
                }

                result = EvaluateImmediateCore(
                    line,
                    stoppedScopeOnly: nested || caller is ImmediateCaller.Hover or ImmediateCaller.Locals,
                    autoDismissNotices: autoDismissNotices
                );
            }

            catch (Exception ex)
            {
                Log.Error("immediate: evaluation failed", ex);
                result = new("Immediate evaluation failed: " + ex.Message, true);
            }

            // Withheld when the line's outcome is said from outside: a compile error's own words
            // go in the panel, and what comes back here once the stopped call is unwound is only
            // the error of being reset (#30).
            if (!silent && _inBreak)
            {
                ClearBreakHoverCache();
            }

            if (!silent && !ticket.Answered)
            {
                // Flush any Debug.Print output produced during design-mode evaluation before
                // showing the expression's return value so console output appears in execution
                // order (#528), without polling while the native Immediate window is open (#551).
                if (!SyncNativeImmediateState() && !_nativeVbeMode)
                {
                    _immediateReader?.Poll(allowAutoCompact: EffectiveProjectMode() != RunMode);
                }

                if (result.Failed || result.Text.Length > 0 || result.HasOutput)
                {
                    _editorSurface?.ShowImmediateResult(result.Text, result.Failed);
                }

                // Guarantee profiler completion notification after Application.Run unwinds even if
                // the macro executed VBA `End` or the native Immediate reader was unavailable (#541).
                if (!result.Failed && ExtractProfilerDoneMarker(line) is { } doneMarker)
                {
                    _editorSurface?.ShowImmediateResult(doneMarker, failed: false);
                }
            }

            if (!silent && DialogWatch.RunningFormHandle(null) == 0)
            {
                _editorSurface?.Focus();
            }

            return result;
        }

        finally
        {
            if (!nested)
            {
                _immediateEvaluationBusy = false;
            }
        }
    }

    private static bool IsReadOnlyImmediateExpression(string line)
    {
        var trimmed = line.TrimStart();
        return trimmed.StartsWith('?')
            || Regex.IsMatch(trimmed, @"^(?:Debug\.)?Print\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    private static string? ExtractProfilerDoneMarker(string line)
    {
        const string prefix = "[XLIDE_PROF_DONE]|";
        var idx = line.IndexOf(prefix, StringComparison.Ordinal);

        if (idx < 0) return null;

        var start = idx + prefix.Length;
        var end = start;

        while (end < line.Length && (char.IsLetterOrDigit(line[end]) || line[end] is '_' or '-'))
        {
            end++;
        }

        return end > start ? line[idx..end] : null;
    }

    private ImmediateEvaluator.Result EvaluateImmediateCore(string line, bool stoppedScopeOnly, bool autoDismissNotices)
    {
        Log.Info($"immediate: evaluate '{(line.Length > 80 ? line[..80] : line)}'");
        var launchStamp = NoteExecutionLaunch();

        try
        {
            return EvaluateImmediateCoreBody(line, stoppedScopeOnly, autoDismissNotices);
        }

        finally
        {
            ClearCompletedExecutionLaunch(launchStamp);
        }
    }

    private ImmediateEvaluator.Result EvaluateImmediateCoreBody(
        string line,
        bool stoppedScopeOnly,
        bool autoDismissNotices
    )
    {
        // An attachment that failed at start-up is retried the moment output is about to
        // matter.
        EnsureImmediateReaderAttached(resetBaseline: false);

        /*
         * STOPPED INSIDE OUR OWN SCRATCH PROCEDURE: clear it before doing anything else.
         *
         * A line that will not compile raises the editor's "Compile error" box, and dismissing it
         * leaves VBA STOPPED INSIDE the scratch module. `Application.Run` never returns, because
         * that call frame is suspended in the debugger, so nothing written after it can ever run:
         * the evaluator's own clean-up, its mode check, and the flag it sets for the next
         * evaluation all sit BENEATH the suspended frame. Three attempts at recovering after the
         * fact failed for that one reason, and the log said so by containing none of their output
         * (2026-08-07).
         *
         * The recovery therefore belongs HERE, on the way into a later evaluation, on a frame
         * that is not suspended. The discriminator is exact rather than a guess about modes: if
         * the editor is stopped and the pane it is stopped in is the scratch module, the session
         * being ended is one this product started and nobody else can be looking at it. A
         * developer stopped at their own breakpoint is in one of their own modules and is never
         * touched.
         */

        // Read the live mode. Cached debugger state can miss a break; inserting a scratch
        // procedure in that interval would reset the user's session.
        int mode;

        try
        {
            mode = EffectiveProjectMode();

            if (mode < 0)
            {
                using var project = _editor.GetObject("ActiveVBProject");
                mode = project?.GetInt32("Mode") ?? -1;
            }
        }

        catch (Exception ex)
        {
            return new("The debugger state could not be read: " + ex.Message, true);
        }

        if (mode == BreakMode)
        {
            // While the native Immediate window is popped out (or native VBE mode is active),
            // never hijack, clear, or send synthetic keystrokes into it (#551).
            if (SyncNativeImmediateState() || _nativeVbeMode)
            {
                return new(NativeImmediateOpenRefusal, true);
            }

            // Native Immediate selection also changes the VBE command target. Restore the code
            // pane before returning keyboard focus to our prompt, or the next Run opens Macros.
            using var pane = _editor.GetObject("ActiveCodePane");

            try
            {
                return _immediateReader?.Evaluate(
                    line,
                    () => ProjectModeNow() == BreakMode,
                    autoDismissNotices: autoDismissNotices
                )
                    ?? new("The native Immediate window is unavailable. The debugger was not reset.", true);
            }

            finally
            {
                try
                {
                    pane?.Invoke("Show");
                }

                catch (Exception ex)
                {
                    Log.Info("immediate: could not restore the code pane: " + ex.Message);
                }
            }
        }

        // Under a line still running, the stopped scope is the only one open: a second scratch
        // procedure above a suspended one is what the busy flag exists to prevent.
        if (stoppedScopeOnly)
        {
            return new("An Immediate evaluation is already in progress.", true);
        }

        if (mode != DesignMode)
        {
            return new("Pause execution before evaluating an Immediate expression.", true);
        }

        // A paused evaluation must use the compiled scope as it stands, without writing any
        // pending source edits into the suspended project.
        _editorSurface?.FlushEdits();

        var evaluator = _immediate;

        if (evaluator is null)
        {
            evaluator = _immediate = new ImmediateEvaluator(_editor);

            // Its scratch module is removed under the same pane-tracker hold as every other
            // remove this product makes (CodePaneTracker.Hold), and mounted only onto a live
            // unlocked VBProject rather than a closed project lingering mid-teardown.
            evaluator.HoldPanes = HoldCodePanes;
            evaluator.SelectHostProject = ResolveLiveWritableProject;

            // PUT THE PROJECT BACK when an evaluation leaves it stopped. A line that will not
            // compile raises the editor's own "Compile error" box, and behind it the project is
            // out of design mode: every evaluation after that answered "Not available while
            // execution is stopped", so one mistyped line made the Immediate window useless until
            // somebody thought to press Reset (measured 2026-08-07 with `?((`).
            //
            // Through the editor's own Reset command, which is what a developer would press, and
            // which this session already knows how to execute. The evaluator notices; it does not
            // reach for COM of its own to fix it.
            evaluator.StoppedUnexpectedly = () =>
            {
                // ASKED ONCE. A reset that was refused will be refused again for the same reason,
                // and asking on every evaluation is what turned one stopped project into a loop
                // that issued Reset, raised its confirmation and tore down panes until the editor
                // faulted in VBE7.DLL and took Excel with it (issue #6, found by chaos.mjs).
                // ASKED ONCE, AND JUDGED LATER.
                //
                // Whether a reset worked cannot be read the instant the command returns: the
                // editor's mode does not turn over that fast, and a first attempt at this checked
                // 9ms afterwards and called a reset refused that had simply not landed yet. The
                // evidence that it failed is being asked AGAIN - arriving here a second time
                // means a whole evaluation has passed and the project is still stopped, which is
                // time that really elapsed rather than a guess about how much would be enough.
                //
                // And nothing here sleeps, deliberately. This runs on the host thread, which is
                // the thread the confirmation's own message loop is on, so waiting for the answer
                // here would be waiting for a thread this call is standing on.
                if (_immediateResetAsked)
                {
                    if (!_immediateResetRefused)
                    {
                        _immediateResetRefused = true;
                        Log.Warn(
                            "immediate: the reset did not take - the project is still "
                                + "stopped an evaluation later. Something declined its confirmation, "
                                + "or the editor will not leave break mode. Press Reset in the editor."
                        );
                    }

                    return;
                }

                Log.Info("immediate: the line left the project stopped, resetting");
                _immediateResetAsked = true;

                try
                {
                    // Reset asks "This action will reset your project, proceed anyway?", and
                    // whatever answers a dialog blocking the host thread would otherwise decline
                    // it - correctly, for a question nobody here asked, and fatally for this one.
                    using (Diagnostics.DialogWatch.ExpectingConfirmation())
                    {
                        ExecuteEditorCommand(VbeCommands.Command.Reset);
                    }
                }

                catch (Exception ex)
                {
                    Log.Info($"immediate: reset FAILED ({ex.GetType().Name}: {ex.Message})");
                }
            };
        }

        // The mode is read now rather than taken from the cached flag. The flag is as old as the
        // last poll, and evaluating during an unnoticed break added a module to a stopped
        // project, which fails in ways that have nothing to do with what the developer typed.
        var stopped = _inBreak;

        try
        {
            using var project = ResolveLiveWritableProject();
            stopped = (project?.GetInt32("Mode") ?? DesignMode) != DesignMode;
        }

        catch (Exception)
        {
            // The cached answer stands.
        }

        SyncNativeImmediateState();
        var result = evaluator.Evaluate(line, stopped);

        if (result.HostRunUnavailable && !stopped)
        {
            if (SyncNativeImmediateState() || _nativeVbeMode)
            {
                return new(NativeImmediateOpenRefusal, true);
            }

            // When the host cannot be reached via window accessibility or VBE document components,
            // or when the host does not expose Application.Run (such as Visio or Outlook), evaluate
            // directly through VBE's own native Immediate window (#452).
            EnsureImmediateReaderAttached(resetBaseline: false);

            if (_immediateReader is not null)
            {
                using var pane = _editor.GetObject("ActiveCodePane");

                try
                {
                    result = _immediateReader.Evaluate(
                        line,
                        () => ProjectModeNow() == DesignMode,
                        "The project is no longer in design mode; the line was not executed.",
                        autoDismissNotices: autoDismissNotices
                    );
                }

                finally
                {
                    try
                    {
                        pane?.Invoke("Show");
                    }

                    catch (Exception ex)
                    {
                        Log.Info("immediate: could not restore the code pane: " + ex.Message);
                    }
                }
            }
        }

        Log.Info(
            $"immediate: {(result.Failed ? "failed" : "ok")}"
                + (result.Text.Length > 0
                    ? $" '{(result.Text.Length > 80 ? result.Text[..80] : result.Text)}'"
                    : string.Empty)
        );

        // Evaluating adds and removes a module, which the analyzer would otherwise report on.
        // The line itself may have added or removed one - `ThisWorkbook.Sheets.Add` - so the
        // watch's question is asked here, now, and a yes catches up everything that follows a
        // component change, the pass included. Left to the next tick, it would race the pass
        // asked for below, and a tick that won would ask for a second one.
        if (!FollowComponentChanges())
        {
            _analysis?.Reanalyse();
        }

        InvalidateWorkbookSavedCache();
        _lastFollowSubstance = null;

        if (
            !_inBreak
            && ActivePaneSelection() is { Module: { Length: > 0 } activeMod, ProjectId: var activeProj }
            && !IsEphemeralComponent(activeMod)
            && (!string.Equals(activeMod, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
                || !string.Equals(activeProj, _shownProject, StringComparison.OrdinalIgnoreCase))
        )
        {
            _activeDesignerTab = null;
            _activeHistoryTab = null;
            _activePqTab = null;
            ShowModuleInSurface(activeMod, activeProj);
        }

        PublishModules();

        return result;
    }

    /// <summary>Answers the surface's menu bar with the items the editor holds right now.</summary>
    private void OnMenuRequested(int[] path)
    {
        try
        {
            var items = VbeMenus.Read(_editor, path);
            _editorSurface?.ShowMenu(path, items);
            Log.Info($"menu: [{string.Join(",", path)}] read, {items.Length} item(s)");
        }

        catch (Exception ex)
        {
            Log.Error($"menu: [{string.Join(",", path)}] could not be read", ex);

            // An empty menu renders as an empty menu, which at least answers the click.
            _editorSurface?.ShowMenu(path, []);
        }
    }

    /// <summary>
    /// Runs a menu item the developer chose from the surface's menu bar.
    ///
    /// Most items are executed exactly where they live, which is what keeps this menu complete: it
    /// can run anything the native menu can, dialogs included. The exceptions are the commands the
    /// session has its own path for, and the windows the surface replaces; those are routed to the
    /// replacement, because executing them natively would either skip the session's bookkeeping or
    /// put a native window on screen that the surface exists to replace.
    /// </summary>
    private void OnMenuExecuteRequested(int[] path)
    {
        using var activityScope = HostActivity.Enter("menuExecute");

        try
        {
            using var control = VbeMenus.ControlAt(_editor, path);

            if (control is null)
            {
                Log.Info($"menu: [{string.Join(",", path)}] no longer exists");
                return;
            }

            var id = control.GetInt32("Id");

            if (RouteMenuCommand(id))
            {
                Log.Info($"menu: [{string.Join(",", path)}] routed as command {id}");
                return;
            }

            if (!control.GetBool("Enabled"))
            {
                // The page draws disabled items as disabled, but its picture is as old as the
                // moment the menu opened, and the editor moves on underneath it.
                _editorSurface?.Notify("That menu item is not available right now.");
                return;
            }

            // The item acts on the module and on the editor's own caret, so both are brought
            // current first: compiling, saving and exporting must see what was just typed.
            _editorSurface?.FlushEdits();

            if (!_inBreak)
            {
                SyncCaretToPane();
            }

            control.Invoke("Execute");
            Log.Info($"menu: [{string.Join(",", path)}] executed ({id})");

            if (id == VbeCommands.Command.ClearAllBreakpoints)
            {
                ForgetBreakpoints();
            }

            // A menu item can start a run, open or close native windows, or mutate VBA code
            // through an external add-in (such as Rubberduck Refresh/Refactor). Refresh the
            // open modules, project tree, and analysis after executing it (#567).
            WatchDebugState();
            RefreshSurfacePlacement();
            ResyncFromModule();
            PublishProjects();
            _analysis?.Reanalyse();
        }

        catch (Exception ex)
        {
            Log.Error($"menu: [{string.Join(",", path)}] could not be executed", ex);
            _editorSurface?.Notify("That menu item could not be run.");
        }
    }

    /// <summary>
    /// Runs a menu command through its surface-side owner instead of the native item, when it has
    /// one. True when the command was taken.
    /// </summary>
    private bool RouteMenuCommand(int id)
    {
        if (VbeCommands.RoutesThroughSession(id))
        {
            ExecuteEditorCommand(id);
            return true;
        }

        switch (id)
        {
            // Editing commands act on the text the developer sees, which is the surface's.
            // Executed natively they would act on the covered pane, and the native find dialog
            // is a modal over an editor nobody is looking at.
            case VbeCommands.Command.Undo:
                _editorSurface?.RunEditorCommand("undo");
                return true;

            case VbeCommands.Command.Redo:
                _editorSurface?.RunEditorCommand("redo");
                return true;

            case VbeCommands.Command.Find:
                _editorSurface?.RunEditorCommand("xlide.search.open");
                return true;

            case VbeCommands.Command.Replace:
                _editorSurface?.RunEditorCommand("xlide.search.replace");
                return true;

            // Windows the surface has its own version of. The native ones were closed at start-up
            // and reopening one would put it behind the surface, which reads as nothing happening.
            case VbeCommands.Command.ImmediateWindow:
                _editorSurface?.RunEditorCommand("xlide.panel.immediate");
                return true;

            case VbeCommands.Command.LocalsWindow:
                _editorSurface?.RunEditorCommand("xlide.panel.locals");
                return true;

            case VbeCommands.Command.PropertiesWindow:
                _editorSurface?.RunEditorCommand("xlide.panel.properties");
                return true;

            case VbeCommands.Command.ProjectExplorer:
                _editorSurface?.Notify("The project explorer is part of the editor and always shown.");
                return true;

            default:
                return false;
        }
    }

    /// <summary>
    /// Drops every breakpoint this add-in recorded, after the editor cleared them all. The record
    /// only mirrors the editor; when the editor forgets, remembering draws dots on lines that no
    /// longer stop anything.
    /// </summary>
    private void ForgetBreakpoints()
    {
        _breakpoints.Clear();
        _pendingBreakpointRestores.Clear();
        _deferredBreakpointRestores.Clear();
        _pendingUserBreakpointToggles.Clear();
        _returnAfterDeferredRestore = null;
        _editorSurface?.ShowBreakpoints([], clearAll: true);
        UpdatePolling();
    }

    /// <summary>
    /// The one shape of an engine round trip made from a surface request handler: capture the
    /// module and its live text on the host thread, answer empty when the session cannot ask,
    /// resolve OFF the host thread under the standard three-second deadline - these ride on
    /// keystrokes, and the developer must never wait for one - log the outcome either way, and
    /// marshal the reply back, because the browser may only be spoken to from the thread that
    /// owns it. A request that fails answers empty rather than never: the editor is left
    /// waiting on nothing.
    ///
    /// Seven handlers were this block copied out with only the ask, the projection, the empty
    /// value and the log verb changing, and the shared policy had already drifted at the edges:
    /// code actions' guard skipped the source it does not use, and four of the seven logged
    /// only non-empty answers, so a feature answering empty was indistinguishable from one
    /// never asked (the audit's B14). Every request logs now, the verbose-dev rule.
    ///
    /// `ask` runs on a pool thread and answers the reply's whole value, empty included, so the
    /// helper holds no null convention of its own. `reply` always runs on the host thread, with
    /// `empty` when the ask threw. `locus` is the position part of the log line ("@120",
    /// "@3..9"), and `describe` names the answer for it. Closed generic instantiations only,
    /// so ahead-of-time compilation is unaffected.
    /// </summary>
    private void AnswerFromEngine<T>(
        string verb,
        string locus,
        T empty,
        Func<AnalysisService, string, string, CancellationToken, Task<T>> ask,
        Action<EditorSurface, T> reply,
        Func<T, string> describe,
        string? forModule = null,
        string? forSource = null,
        CancellationTokenSource? ownedOuter = null
    )
    {
        // The shown module unless a caller names another, with that module's text in hand.
        var surface = _editorSurface;
        var module = forModule ?? surface?.Module;
        var source = forModule is null ? surface?.Text : forSource;

        if (surface is null || module is null || source is null || _analysis is not { } analysis)
        {
            ownedOuter?.Dispose();

            if (_editorSurface is { } idle)
            {
                reply(idle, empty);
            }

            return;
        }

        _ = Task.Run(
            async () =>
            {
                var value = empty;

                try
                {
                    if (ownedOuter is not { IsCancellationRequested: true })
                    {
                        using var deadline = ownedOuter is not null
                            ? CancellationTokenSource.CreateLinkedTokenSource(ownedOuter.Token)
                            : new CancellationTokenSource();
                        deadline.CancelAfter(TimeSpan.FromSeconds(3));
                        value = await ask(analysis, module, source, deadline.Token).ConfigureAwait(false);
                        Log.Info($"{verb}: {module}{locus} -> {describe(value)}");
                    }
                }

                catch (OperationCanceledException) when (ownedOuter is { IsCancellationRequested: true })
                {
                    // Superseded by a newer request; settle quietly with empty.
                }

                catch (Exception ex)
                {
                    Log.Info($"{verb}: {module}{locus} failed ({ex.GetType().Name})");
                }

                finally
                {
                    ownedOuter?.Dispose();
                }

                surface.RunOnHostThread(() => reply(surface, value));
            },
            CancellationToken.None
        );
    }

    /// <summary>Answers a completion request from the surface.</summary>
    private void OnCompletionRequested(int requestId, int offset, string? triggerCharacter)
    {
        var projectId = _shownProject;
        AnswerFromEngine<SurfaceCompletionItem[]>(
            "completion",
            $"@{offset}",
            [],
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .CompleteAsync(
                        module,
                        source,
                        offset,
                        token,
                        triggerCharacter: triggerCharacter,
                        projectId: projectId
                    )
                    .ConfigureAwait(false);
                return answered is null
                    ? []
                    :
                    [
                        .. answered.Select(
                            item => new SurfaceCompletionItem(
                                item.Label,
                                item.Kind,
                                item.Detail,
                                item.Documentation,
                                item.InsertText,
                                item.FilterText,
                                item.SortText
                            )
                        )
                    ];
            },
            (surface, items) => surface.ShowCompletions(requestId, items),
            items => $"{items.Length} item(s)"
        );
    }

    /// <summary>
    /// Where an Immediate line is set into a module for the engine to answer about it: the module,
    /// the text with the line in it, where the line starts in that text, and how the line's
    /// leading `?` was spelled out, so offsets map both ways.
    /// </summary>
    private sealed record ImmediateScope(
        string Module,
        string? ProjectId,
        string Source,
        int LineStart,
        int QuestionAt,
        int Shift
    );

    /// <summary>The name of the procedure an Immediate line is set into outside break mode.</summary>
    private const string ImmediateProbeName = "XlideImmediateLine";

    /// <summary>
    /// The text the engine is asked about for an Immediate line (#97): the line set into the code
    /// it will run in. In break mode that is the stopped procedure, so the line goes in just
    /// above the stopped statement and the procedure's locals are in scope, as the native window
    /// offers them. Otherwise it is the module on screen, with the line in a procedure of its own
    /// at the end. A leading `?` is spelled `Debug.Print`, the statement it stands for. Null when
    /// there is no module to set it into.
    /// </summary>
    private ImmediateScope? ImmediateScopeFor(string line)
    {
        var lead = line.Length - line.TrimStart().Length;
        var questionAt = line.Length > lead && line[lead] == '?' ? lead : -1;
        const string spelled = "Debug.Print ";
        var statement = questionAt >= 0 ? line[..questionAt] + spelled + line[(questionAt + 1)..] : line;
        var shift = questionAt >= 0 ? spelled.Length - 1 : 0;

        var surface = _editorSurface;

        if (_inBreak)
        {
            var (frameModule, frameProjectId, _, frameLine) = ResolveActivePausedWatchFrame();
            var module = frameModule ?? _lastStopFollowed?.Module;
            var projectId = frameProjectId ?? _lastStopFollowed?.ProjectId ?? _shownProject;
            var rawLine = frameLine >= 1 ? frameLine : (_lastStopFollowed?.Line ?? 0);

            if (
                module is not null && rawLine >= 1 && surface?.TextOf(module, DisplayFromProjectId(projectId)) is {
                } stopped
            )
            {
                var stopLine = MapSurfaceLineIfDeferred(projectId, null, module, rawLine);

                // The start of the stopped (or viewed Call Stack frame's) line, counted the way the engine counts
                // offsets.
                var at = 0;

                for (var seen = 1; seen < stopLine && at >= 0; seen++)
                {
                    at = stopped.IndexOf('\n', at);
                    at = at < 0 ? -1 : at + 1;
                }

                if (at >= 0)
                {
                    return new ImmediateScope(
                        module,
                        projectId,
                        stopped[..at] + statement + "\r\n" + stopped[at..],
                        at,
                        questionAt,
                        shift
                    );
                }
            }
        }

        if (surface is { Module: { } shown, Text: { } text })
        {
            var head = text + "\r\n\r\nPublic Sub " + ImmediateProbeName + "()\r\n";
            return new ImmediateScope(
                shown,
                _shownProject,
                head + statement + "\r\nEnd Sub\r\n",
                head.Length,
                questionAt,
                shift
            );
        }

        return null;
    }

    /// <summary>An offset into the Immediate line, as an offset into its scope's text.</summary>
    private static int IntoScope(ImmediateScope scope, int offset) =>
        scope.LineStart + offset + (scope.QuestionAt >= 0 && offset > scope.QuestionAt ? scope.Shift : 0);

    /// <summary>An offset into the scope's text, back on the Immediate line, clamped to it.</summary>
    private static int OutOfScope(ImmediateScope scope, int offset, int lineLength)
    {
        var at = offset - scope.LineStart;

        if (scope.QuestionAt >= 0 && at > scope.QuestionAt)
        {
            at = Math.Max(scope.QuestionAt + 1, at - scope.Shift);
        }

        return Math.Clamp(at, 0, lineLength);
    }

    /// <summary>
    /// Answers one of the code window's three questions about the Immediate entry line (#97),
    /// through the same engine round trip and the same replies the code window gets.
    /// </summary>
    private void OnImmediateQuestion(string kind, int requestId, string line, int offset, string? triggerCharacter)
    {
        var scope = ImmediateScopeFor(line);

        if (scope is null)
        {
            switch (kind)
            {
                case "completion":
                    _editorSurface?.ShowCompletions(requestId, []);
                    break;

                case "hover":
                    _editorSurface?.ShowHover(requestId, null);
                    break;

                default:
                    _editorSurface?.ShowSignatureHelp(requestId, null);
                    break;
            }

            return;
        }

        var at = IntoScope(scope, offset);
        var locus = $"@immediate {offset} in {scope.Module}";

        switch (kind)
        {
            case "completion":
                AnswerFromEngine<SurfaceCompletionItem[]>(
                    "completion",
                    locus,
                    [],
                    async (analysis, module, source, token) =>
                    {
                        var answered = await analysis
                            .CompleteAsync(
                                module,
                                source,
                                at,
                                token,
                                sendSource: true,
                                triggerCharacter: triggerCharacter,
                                projectId: scope.ProjectId
                            )
                            .ConfigureAwait(false);
                        return answered is null
                            ? []
                            :
                            [
                                .. answered
                                    .Where(
                                        item =>
                                            !string.Equals(
                                                item.Label,
                                                ImmediateProbeName,
                                                StringComparison.OrdinalIgnoreCase
                                            )
                                    )
                                    .Select(
                                        item => new SurfaceCompletionItem(
                                            item.Label,
                                            item.Kind,
                                            item.Detail,
                                            item.Documentation,
                                            item.InsertText,
                                            item.FilterText,
                                            item.SortText
                                        )
                                    )
                            ];
                    },
                    (surface, items) => surface.ShowCompletions(requestId, items),
                    items => $"{items.Length} item(s)",
                    scope.Module,
                    scope.Source
                );
                break;

            case "hover":
                AnswerFromEngine<SurfaceHoverPayload?>(
                    "hover",
                    locus,
                    null,
                    async (analysis, module, source, token) =>
                    {
                        var answered = await analysis
                            .HoverAsync(module, source, at, token, sendSource: true, projectId: scope.ProjectId)
                            .ConfigureAwait(false);
                        return answered is null
                            ? null
                            : new SurfaceHoverPayload(
                                answered.Signature,
                                answered.Details,
                                answered.Documentation,
                                OutOfScope(scope, answered.Span.Start, line.Length),
                                OutOfScope(scope, answered.Span.End, line.Length)
                            );
                    },
                    (surface, payload) => surface.ShowHover(requestId, payload),
                    payload => payload is null ? "nothing" : payload.Signature,
                    scope.Module,
                    scope.Source
                );
                break;

            default:
                AnswerFromEngine<SurfaceSignatureInfo?>(
                    "signature",
                    locus,
                    null,
                    async (analysis, module, source, token) =>
                    {
                        var answered = await analysis
                            .SignatureHelpAsync(module, source, at, token, sendSource: true, projectId: scope.ProjectId)
                            .ConfigureAwait(false);
                        return answered is null
                            ? null
                            : new SurfaceSignatureInfo(
                                answered.Label,
                                [
                                    .. answered.Parameters.Select(
                                        parameter => new SurfaceSignatureParameter(
                                            parameter.Label,
                                            parameter.Documentation
                                        )
                                    )
                                ],
                                answered.ActiveParameter,
                                answered.Documentation,
                                answered.Details
                            );
                    },
                    (surface, payload) => surface.ShowSignatureHelp(requestId, payload),
                    payload => payload is null ? "nothing" : payload.Label,
                    scope.Module,
                    scope.Source
                );
                break;
        }
    }

    private readonly object _breakHoverLock = new();
    private readonly Dictionary<string, string?> _breakHoverCache = new(StringComparer.OrdinalIgnoreCase);
    private int _breakHoverEpoch;

    private void ClearBreakHoverCache()
    {
        lock (_breakHoverLock)
        {
            _breakHoverCache.Clear();
            _breakHoverEpoch++;
        }
    }

    private sealed record BreakHoverContext(
        string? StopProjectId,
        string? StopModule,
        int? StopLine,
        string? StopProcedure,
        string? NativeBaseline,
        (string Edited, string? Baseline)[] OtherPendingModules
    );

    private BreakHoverContext? CaptureBreakHoverContext(string? hoveredModule, string? hoverProjectId)
    {
        if (!_inBreak)
        {
            return null;
        }

        var trueStop = _breakStop.TrueStop;
        var stopProjectId = trueStop?.ProjectId ?? _lastStopFollowed?.ProjectId;
        var stopModule = trueStop?.Module ?? _lastStopFollowed?.Module;
        var stopLine = trueStop?.Line ?? _lastStopFollowed?.Line;
        var stopProcedure = _breakStop.TrueStopProcedure;

        // When the developer selected a caller frame in the Call Stack panel, VBE7 evaluates
        // Locals, Watches, and Immediate in that viewed frame rather than frame 0 (#636).
        if (_breakStop.ViewingFrameIndex > 0 && _callStackFrames.Count > 0)
        {
            var idx = Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1);
            var frame = _callStackFrames[idx];

            if (!string.IsNullOrWhiteSpace(frame.Module))
            {
                stopModule = frame.Module;

                if (!string.IsNullOrWhiteSpace(frame.Project))
                {
                    stopProjectId = ProjectIdFromDisplay(frame.Project) ?? stopProjectId;
                }

                stopProcedure = string.IsNullOrWhiteSpace(frame.Procedure) ? null : frame.Procedure.Trim();
                stopLine = idx < _callStackNativeLines.Count
                    && _callStackNativeLines[idx] is { } nl and >= 1 ? nl : frame.Line;
            }
        }

        string? nativeBaseline = null;
        string? hoveredDisplay = null;
        var otherPending = Array.Empty<(string Edited, string? Baseline)>();

        if (!string.IsNullOrEmpty(hoveredModule))
        {
            hoveredDisplay = DisplayFromProjectId(hoverProjectId);
            var key = WrittenKey(hoveredModule, hoveredDisplay);

            if (!_breakNativeBaselines.TryGetValue(key, out nativeBaseline))
            {
                nativeBaseline = _editorSurface?.NativeBaselineOf(hoveredModule, hoveredDisplay);

                if (nativeBaseline is null)
                {
                    _writtenModules.TryGetValue(key, out nativeBaseline);
                }
            }
        }

        if (string.IsNullOrEmpty(stopProcedure) && stopLine is { } line && nativeBaseline is not null)
        {
            stopProcedure = HoverExpression.EnclosingProcedureNameAtLine(nativeBaseline, line);
        }

        if (_editorSurface is { HasPendingEdits: true } surface)
        {
            var pending = surface.PendingDocumentsWithBaselines();

            if (pending.Count > 0)
            {
                var others = new List < (string Edited, string? Baseline) > (pending.Count);

                foreach (var (modName, projDisplay, pendingText, docBaseline) in pending)
                {
                    var sameProject = hoveredDisplay is null
                        || projDisplay is null
                        || string.Equals(projDisplay, hoveredDisplay, StringComparison.OrdinalIgnoreCase);

                    if (
                        !string.IsNullOrEmpty(hoveredModule)
                        && sameProject
                        && string.Equals(modName, hoveredModule, StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        nativeBaseline ??= docBaseline;
                        continue;
                    }

                    var resolvedBase = docBaseline;

                    if (resolvedBase is null)
                    {
                        var otherKey = WrittenKey(modName, projDisplay);

                        if (!_breakNativeBaselines.TryGetValue(otherKey, out resolvedBase))
                        {
                            _writtenModules.TryGetValue(otherKey, out resolvedBase);
                        }
                    }

                    others.Add((pendingText, resolvedBase));
                }

                if (others.Count > 0)
                {
                    otherPending = [.. others];
                }
            }
        }

        return new BreakHoverContext(stopProjectId, stopModule, stopLine, stopProcedure, nativeBaseline, otherPending);
    }

    private (string Expression, string Value, int Start, int End)? ResolveBreakHoverValue(
        string module,
        string? projectId,
        string source,
        int offset,
        string? staticSignature,
        string[]? staticDetails,
        bool hasStaticAnalysis,
        BreakHoverContext? hoverContext,
        CancellationToken token
    )
    {
        if (!_inBreak || token.IsCancellationRequested)
        {
            return null;
        }

        // Only evaluate in the module execution is currently paused in; hovering a symbol
        // in another module could resolve against a different local scope.
        var stopModule = hoverContext?.StopModule ?? _lastStopFollowed?.Module;
        var stopProjectId = hoverContext?.StopProjectId ?? _lastStopFollowed?.ProjectId;

        if (
            !string.IsNullOrEmpty(stopModule)
            && (!string.Equals(stopModule, module, StringComparison.OrdinalIgnoreCase)
                || (stopProjectId is not null
                    && projectId is not null
                    && !string.Equals(stopProjectId, projectId, StringComparison.OrdinalIgnoreCase)))
        )
        {
            return null;
        }

        var candidate = HoverExpression.ExtractCandidate(source, offset, allowLiteralSubscripts: true);

        if (candidate is null)
        {
            return null;
        }

        var expr = candidate.Value.Expression;

        if (!HoverExpression.IsSafeToEvaluate(expr, staticSignature, staticDetails, allowLiteralSubscripts: true))
        {
            return null;
        }

        var rootIdent = HoverExpression.RootIdentifier(expr);
        var hasSubscripts = expr.Contains('(');
        var isSimpleExpr = !expr.Contains('.') && !hasSubscripts;
        var pausedProcedure = hoverContext?.StopProcedure;

        if (
            string.IsNullOrEmpty(pausedProcedure) && hoverContext?.StopLine is { } stopLine
            && (hoverContext.NativeBaseline ?? source) is { } procSource
        )
        {
            pausedProcedure = HoverExpression.EnclosingProcedureNameAtLine(procSource, stopLine);
        }

        var snapshot = _ghostReaders?.Locals;
        var hasLocalsSnapshot = snapshot is { Rows.Count: > 0 }
            && HoverExpression.LocalsContextMatchesFrame(snapshot.Context, module, pausedProcedure);
        var isBoundInNativeLocals = false;
        string? localSnapshotValue = null;
        string? localSnapshotType = null;
        var moduleArrayInLocals = false;

        if (hasLocalsSnapshot)
        {
            var rows = snapshot!.Rows;
            string? currentDepth0Expr = null;

            for (var i = 0; i < rows.Count; i++)
            {
                var row = rows[i];

                if (row.Depth == 0)
                {
                    currentDepth0Expr = row.Expression;

                    if (
                        !(row.Expandable && string.Equals(row.Expression, module, StringComparison.OrdinalIgnoreCase))
                        && string.Equals(row.Expression, rootIdent, StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        isBoundInNativeLocals = true;
                        localSnapshotValue = row.Value;
                        localSnapshotType = row.Type;
                        break;
                    }
                }

                if (
                    row.Depth == 1
                    && (string.Equals(currentDepth0Expr, module, StringComparison.OrdinalIgnoreCase)
                        || string.Equals(currentDepth0Expr, "Me", StringComparison.OrdinalIgnoreCase))
                    && string.Equals(row.Expression, rootIdent, StringComparison.OrdinalIgnoreCase)
                    && HoverExpression.IsAllocatedArrayDebuggerType(row.Type)
                )
                {
                    moduleArrayInLocals = true;
                }
            }
        }

        var hoveredProc = HoverExpression.EnclosingProcedureName(source, offset);
        var inOtherHoveredProc = !string.IsNullOrEmpty(hoveredProc)
            && !string.IsNullOrEmpty(pausedProcedure)
            && !string.Equals(hoveredProc, pausedProcedure, StringComparison.OrdinalIgnoreCase);
        var shadowedInOtherHoveredProc = inOtherHoveredProc
            && HoverExpression.IsDeclaredLocallyInProcedure(source, hoveredProc!, rootIdent);

        // Fast path: serve top-level locals of the active paused/viewed procedure straight from
        // the mirrored Locals snapshot without touching VBE7's Immediate window (including
        // `[Type]` summaries for allocated arrays, UDTs, and objects whose Value cell VBE7 leaves
        // blank, #636). Depth-0 locals (other than `Me`) belong strictly to `pausedProcedure`.
        if (isSimpleExpr && isBoundInNativeLocals)
        {
            if (
                shadowedInOtherHoveredProc
                || (inOtherHoveredProc && !string.Equals(rootIdent, "Me", StringComparison.OrdinalIgnoreCase))
            )
            {
                return null;
            }

            if (!string.IsNullOrEmpty(localSnapshotValue))
            {
                return localSnapshotValue.StartsWith('<') && localSnapshotValue.EndsWith('>')
                    ? null
                    : (expr, localSnapshotValue, candidate.Value.Start, candidate.Value.End);
            }

            return !string.IsNullOrWhiteSpace(localSnapshotType)
                ? (expr, $"[{localSnapshotType.Trim()}]", candidate.Value.Start, candidate.Value.End)
                : null;
        }

        // For literal-subscripted expressions (such as `myarray(0, 0)` or `pts(1).X`), first try
        // expanded Locals/Watches rows directly, then strictly require proof that the root symbol
        // is an allocated array variable so hover can never invoke a Function or default member (#636).
        if (hasSubscripts)
        {
            if (shadowedInOtherHoveredProc)
            {
                return null;
            }

            var normalizedTarget = Regex.Replace(expr, @"\s+", string.Empty);

            if (hasLocalsSnapshot)
            {
                var lRows = snapshot!.Rows;

                for (var i = 0; i < lRows.Count; i++)
                {
                    if (lRows[i].Depth <= 0) continue;

                    var qualified = QualifyTreeExpression(
                        i,
                        lRows.Count,
                        idx => (lRows[idx].Expression, lRows[idx].Depth)
                    );
                    var normalizedQual = Regex.Replace(qualified, @"\s+", string.Empty);
                    var strippedModulePrefix = qualified.StartsWith(module + ".", StringComparison.OrdinalIgnoreCase)
                        ? Regex.Replace(qualified[(module.Length + 1)..], @"\s+", string.Empty)
                        : null;

                    if (
                        string.Equals(normalizedQual, normalizedTarget, StringComparison.OrdinalIgnoreCase)
                        || (strippedModulePrefix is not null
                            && string.Equals(
                                strippedModulePrefix,
                                normalizedTarget,
                                StringComparison.OrdinalIgnoreCase
                            ))
                    )
                    {
                        var val = lRows[i].Value;

                        if (!string.IsNullOrEmpty(val) && !(val.StartsWith('<') && val.EndsWith('>')))
                        {
                            return (expr, val, candidate.Value.Start, candidate.Value.End);
                        }

                        if (!string.IsNullOrWhiteSpace(lRows[i].Type))
                        {
                            return (expr, $"[{lRows[i].Type.Trim()}]", candidate.Value.Start, candidate.Value.End);
                        }
                    }
                }
            }

            if (_ghostReaders?.Watches is { Count: > 0 } wRows)
            {
                var currentWatchInScope = true;

                for (var i = 0; i < wRows.Count; i++)
                {
                    if (wRows[i].Depth == 0)
                    {
                        currentWatchInScope = HoverExpression.WatchContextMatchesFrame(
                            wRows[i].Context,
                            module,
                            pausedProcedure
                        );
                    }

                    if (!currentWatchInScope)
                    {
                        continue;
                    }

                    var qualified = QualifyTreeExpression(
                        i,
                        wRows.Count,
                        idx => (wRows[idx].Expression, wRows[idx].Depth)
                    );
                    var normalizedQual = Regex.Replace(qualified, @"\s+", string.Empty);

                    if (string.Equals(normalizedQual, normalizedTarget, StringComparison.OrdinalIgnoreCase))
                    {
                        var val = wRows[i].Value;

                        if (!string.IsNullOrEmpty(val) && !(val.StartsWith('<') && val.EndsWith('>')))
                        {
                            return (expr, val, candidate.Value.Start, candidate.Value.End);
                        }
                    }
                }
            }

            var rootProvenAllocatedArray = (isBoundInNativeLocals
                && HoverExpression.IsAllocatedArrayDebuggerType(localSnapshotType))
                || moduleArrayInLocals
                || (_ghostReaders?.Watches is { Count: > 0 } watchSnap
                    && watchSnap.Any(
                        w => w.Depth == 0
                            && HoverExpression.WatchContextMatchesFrame(w.Context, module, pausedProcedure)
                            && string.Equals(w.Expression, rootIdent, StringComparison.OrdinalIgnoreCase)
                            && HoverExpression.IsAllocatedArrayDebuggerType(w.Type)
                    ));

            if (!rootProvenAllocatedArray)
            {
                return null;
            }
        }

        // Guard VBE7's Immediate window: evaluating `? unboundIdent` in Break Mode ignores
        // Option Explicit and silently allocates an implicit Variant local in the active stack
        // frame, which then forces a project Reset when deferred `Dim` edits are committed (#607).
        if (
            !HoverExpression.CanEvaluateBreakHoverInImmediate(
                expr,
                source,
                offset,
                hoverContext?.NativeBaseline,
                pausedProcedure,
                hasStaticAnalysis,
                staticSignature,
                staticDetails,
                hasLocalsSnapshot,
                isBoundInNativeLocals,
                hoverContext?.OtherPendingModules
            )
        )
        {
            return null;
        }

        int epoch;

        lock (_breakHoverLock)
        {
            epoch = _breakHoverEpoch;

            if (_breakHoverCache.TryGetValue(expr, out var cached))
            {
                return cached is null ? null : (expr, cached, candidate.Value.Start, candidate.Value.End);
            }
        }

        // Never evaluate Break-Mode hover expressions through the native Immediate window while
        // the developer has it popped out or switched to native VBE (#551); cached values and
        // Locals-snapshot matches above are still served safely.
        if (token.IsCancellationRequested || !_inBreak || _nativeImmediateOpen || _nativeVbeMode)
        {
            return null;
        }

        // Fallback silent evaluation in the paused stack frame for locals when LocalsReader
        // is empty/unavailable, module-level/global variables, and simple member chains (#518).
        string? formatted = null;
        Interlocked.Increment(ref _silentImmediateReads);

        try
        {
            var answer = EvaluateImmediateAway($"? {expr}", ImmediateCaller.Hover, 450, token);

            if (answer.Ran && !answer.Failed)
            {
                formatted = HoverExpression.FormatLiveValue(answer.Text);
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"hover: break-mode evaluation of '{expr}' failed: {ex.Message}");
        }

        finally
        {
            // Keep the Immediate poller suppressed briefly so the async native reader does not
            // echo this silent evaluation into the Immediate panel, without delaying the hover.
            _ = Task
                .Delay(500, CancellationToken.None)
                .ContinueWith(
                    _ => Interlocked.Decrement(ref _silentImmediateReads),
                    CancellationToken.None,
                    TaskContinuationOptions.None,
                    TaskScheduler.Default
                );
        }

        lock (_breakHoverLock)
        {
            if (_breakHoverEpoch == epoch)
            {
                _breakHoverCache[expr] = formatted;
            }
        }

        return formatted is null ? null : (expr, formatted, candidate.Value.Start, candidate.Value.End);
    }

    /// <summary>Answers a hover request from the surface, the same way a completion is.</summary>
    private void OnHoverRequested(int requestId, int offset)
    {
        // Supersede any in-flight hover without disposing it here; the worker owns disposal so
        // CreateLinkedTokenSource never races with Dispose().
        var previous = Interlocked.Exchange(ref _hoverCts, null);

        if (previous is not null)
        {
            try
            {
                previous.Cancel();
            }

            catch (ObjectDisposedException) { }
        }

        // An attribute annotation under the caret is this session's to explain, not the engine's:
        // what it writes, and what the module has now.
        if (
            _editorSurface is { Module: { } hoveredModule, Text: { } hoveredText } surface
            && AttributeHover(hoveredModule, _shownProject, hoveredText, offset) is { } ours
        )
        {
            surface.ShowHover(requestId, ours);
            return;
        }

        var hoverCts = new CancellationTokenSource();
        Interlocked.Exchange(ref _hoverCts, hoverCts);
        var hoverProjectId = _shownProject;
        var hoverContext = CaptureBreakHoverContext(_editorSurface?.Module, hoverProjectId);

        // Even when the static analyzer is unavailable, Break-Mode data tips still work.
        if (
            _analysis is null
                && _inBreak
                && _editorSurface is { Module: { } breakModule, Text: { } breakText } breakSurface
        )
        {
            _ = Task.Run(() =>
            {
                try
                {
                    var live = ResolveBreakHoverValue(breakModule, hoverProjectId, breakText, offset, null, null, hasStaticAnalysis: false, hoverContext, hoverCts.Token);
                    var payload = live is null ? null : new SurfaceHoverPayload(string.Empty, [], null, live.Value.Start, live.Value.End, live.Value.Expression, live.Value.Value);
                    breakSurface.RunOnHostThread(() => breakSurface.ShowHover(requestId, payload));
                }

                catch (OperationCanceledException) { }

                finally
                {
                    hoverCts.Dispose();
                }
            });
            return;
        }

        AnswerFromEngine<SurfaceHoverPayload?>(
            "hover",
            $"@{offset}",
            null,
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .HoverAsync(module, source, offset, token, projectId: hoverProjectId)
                    .ConfigureAwait(false);
                var live = ResolveBreakHoverValue(
                    module,
                    hoverProjectId,
                    source,
                    offset,
                    answered?.Signature,
                    answered?.Details,
                    hasStaticAnalysis: analysis.IsReady,
                    hoverContext,
                    token
                );

                if (answered is not null)
                {
                    return new SurfaceHoverPayload(
                        answered.Signature,
                        answered.Details,
                        answered.Documentation,
                        live is { } lStart ? lStart.Start : answered.Span.Start,
                        live is { } lEnd ? lEnd.End : answered.Span.End,
                        live?.Expression,
                        live?.Value
                    );
                }

                return live is null
                    ? null
                    : new SurfaceHoverPayload(
                        string.Empty,
                        [],
                        null,
                        live.Value.Start,
                        live.Value.End,
                        live.Value.Expression,
                        live.Value.Value
                    );
            },
            (surface, payload) => surface.ShowHover(requestId, payload),
            payload => payload is null
                ? "nothing"
                : payload.LiveValue is not null ? $"{payload.LiveExpression} = {payload.LiveValue}" : payload.Signature,
            ownedOuter: hoverCts
        );
    }

    /// <summary>Answers a call-tip request from the surface, the same way a hover is answered.</summary>
    private void OnSignatureHelpRequested(int requestId, int offset)
    {
        var projectId = _shownProject;
        AnswerFromEngine<SurfaceSignatureInfo?>(
            "signature",
            $"@{offset}",
            null,
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .SignatureHelpAsync(module, source, offset, token, projectId: projectId)
                    .ConfigureAwait(false);
                return answered is null
                    ? null
                    : new SurfaceSignatureInfo(
                        answered.Label,
                        [
                            .. answered.Parameters.Select(
                                parameter => new SurfaceSignatureParameter(parameter.Label, parameter.Documentation)
                            )
                        ],
                        answered.ActiveParameter,
                        answered.Documentation,
                        answered.Details
                    );
            },
            (surface, payload) => surface.ShowSignatureHelp(requestId, payload),
            payload => payload is null ? "nothing" : payload.Label
        );
    }

    /// <summary>
    /// Answers a Smart Enter request from the surface: what the Enter that just went in should
    /// leave behind. Answered the way a completion is: capture on the host thread, resolve off
    /// it, marshal the answer back. A request that fails answers empty rather than never.
    /// </summary>
    private void OnSmartEnterRequested(int requestId, int offset)
    {
        // Captured on the host thread, before the hop: the developer's typing choices decide
        // what Enter leaves behind, and reading them off the session from a background task
        // would race a settings change.
        var typing = _settings;

        AnswerFromEngine<(SurfaceTextEdit[] Edits, int? Caret)>(
            "smartEnter",
            $"@{offset}",
            ([], null),
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .SmartEnterAsync(module, source, offset, typing, token)
                    .ConfigureAwait(false);
                return answered is null
                    ? ([], null)
                    : (
                        [.. answered.Edits.Select(edit => new SurfaceTextEdit(edit.Start, edit.End, edit.Text))],
                        answered.Caret
                    );
            },
            (surface, value) => surface.ShowSmartEnter(requestId, value.Edits, value.Caret),
            value => $"{value.Edits.Length} edit(s)"
        );
    }

    /// <summary>
    /// Answers a canonical-case request from the surface: the case corrections for a span,
    /// resolved from the same project facts completion uses.
    /// </summary>
    private void OnCanonicalCaseRequested(int requestId, int start, int end, bool single, bool completeHeader) =>
        AnswerFromEngine<SurfaceTextEdit[]>(
            "canonicalCase",
            $"@{start}..{end}",
            [],
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .CanonicalCaseAsync(module, source, start, end, single, completeHeader, token)
                    .ConfigureAwait(false);
                return answered is null
                    ? []
                    : [.. answered.Select(edit => new SurfaceTextEdit(edit.Start, edit.End, edit.Text))];
            },
            (surface, edits) => surface.ShowCanonicalCase(requestId, edits),
            edits => $"{edits.Length} edit(s)"
        );

    /// <summary>
    /// Answers a loop-sync request from the surface: the paired iterator rename, when the edit
    /// at the offset touched one side of a For/Next pair.
    /// </summary>
    private void OnLoopSyncRequested(int requestId, int offset) =>
        AnswerFromEngine<SurfaceTextEdit[]>(
            "loopSync",
            $"@{offset}",
            [],
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .LoopSyncAsync(module, source, offset, token)
                    .ConfigureAwait(false);
                return answered is null
                    ? []
                    : [.. answered.Select(edit => new SurfaceTextEdit(edit.Start, edit.End, edit.Text))];
            },
            (surface, edits) => surface.ShowLoopSync(requestId, edits),
            edits => $"{edits.Length} edit(s)"
        );

    /// <summary>
    /// Answers a quick-fix request from the surface: what can be fixed over a span, and the edits
    /// that would fix it. Answered the same way a hover is, and empty on failure for the same
    /// reason - a lightbulb that does not appear is what the developer already sees when there is
    /// nothing to fix.
    /// </summary>
    private void OnCodeActionsRequested(int requestId, int start, int end, string? forModule, string? forProject)
    {
        // Read on the host thread, where the shown project is decided, for the fixes this
        // session offers itself alongside the engine's (#23's attributes).
        //
        // THE PROBLEMS PANE ASKS FOR A FINDING'S MODULE, which need not be the shown one: its
        // right-click carries the finding's fixes (the owner, 2026-09-05). The module's text is
        // the page's copy when the page holds one and the editor's otherwise, read here on the
        // host thread before the engine is asked.
        var shownProject = _shownProject;
        var projectId = forModule is null ? shownProject : ProjectIdFromDisplay(forProject) ?? shownProject;
        var declareVariablePosition = _settings.DeclareVariablePosition;
        string? forSource = null;

        if (forModule is not null)
        {
            forSource = _editorSurface?.TextOf(forModule, forProject);

            if (forSource is null)
            {
                using var component = FindComponent(forModule, projectId, out _);
                forSource = component is null ? null : ProjectReader.ReadSource(component);
            }
        }

        AnswerFromEngine<SurfaceCodeAction[]>(
            "codeAction",
            $"@{start}..{end}",
            [],
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .CodeActionsAsync(
                        module,
                        start,
                        end,
                        token,
                        projectId: forModule is null ? null : projectId,
                        declareVariablePosition: declareVariablePosition
                    )
                    .ConfigureAwait(false);
                return
                [
                    .. answered.Select(
                        action => new SurfaceCodeAction(
                            action.Title,
                            action.IsPreferred ?? false,
                            action.Code,
                            action.Span.Start,
                            action.Span.End,
                            [.. action.Edits.Select(edit => new SurfaceTextEdit(edit.Start, edit.End, edit.Text))],
                            // Carried through, not dropped: a fix the engine names for the HOST to
                            // perform - adding a library reference - has no edits at all, and without
                            // these two it arrived as an entry that did nothing when chosen.
                            action.Command,
                            // WITH THE PROJECT THIS REQUEST WAS ABOUT ON THE END. The engine names a
                            // project by the id it was seeded under; the host addresses one by the name
                            // it shows, and translating between the two is this side's job. Without it
                            // the fix would land on whichever project happened to be active, which with
                            // two workbooks open is a reference added to the wrong one - the class of
                            // defect the project identity exists to prevent (2026-08-07).
                            action.Command is null
                                ? action.Arguments
                                : WithProject(action.Arguments, DisplayFromProjectId(projectId)),
                            // The engine's dry run said this one would leave a new error. It still
                            // travels, so the page can say what it did not offer and why.
                            action.Refused
                        )
                    ),
                    .. AttributeCodeActions(module, projectId, source, start, end),
                    .. PredeclareCodeActions(module, projectId, source, start, end)
                ];
            },
            (surface, actions) => surface.ShowCodeActions(requestId, actions),
            DescribeFixes,
            forModule,
            forSource
        );
    }

    /// <summary>
    /// The log's line for a lightbulb's fixes: how many, and each one the engine's dry run
    /// withheld with the start of its reason, so a fix that did not appear can be explained
    /// from the log alone.
    /// </summary>
    private static string DescribeFixes(SurfaceCodeAction[] actions)
    {
        var withheld = actions
            .Where(one => one.Refused is not null)
            .Select(one => $"'{one.Title}': {(one.Refused!.Length <= 110 ? one.Refused : one.Refused[..107] + "...")}")
            .ToArray();

        return withheld.Length == 0
            ? $"{actions.Length} fix(es)"
            : $"{actions.Length - withheld.Length} fix(es); withheld {string.Join("; ", withheld)}";
    }

    /// <summary>
    /// Answers the lightbulb's question before it offers a refactoring: which of the candidates a
    /// caret or a selection raised would the engine's own planners carry out. Off the host thread
    /// like every language request, and empty on failure - the page offers nothing it was not
    /// told would work, so an empty answer is a lightbulb without refactorings, never a wrong one.
    /// </summary>
    private void OnRefactoringsRequested(int requestId, Xlide.Vbe.Core.Engine.EngineRefactorCandidate[] candidates) =>
        AnswerFromEngine<SurfaceRefactorVerdict[]>(
            "refactorings",
            $" ({string.Join(", ", candidates.Select(one => one.Kind))})",
            [],
            async (analysis, module, source, token) =>
            {
                var answered = await analysis
                    .RefactoringsAsync(module, candidates, token)
                    .ConfigureAwait(false);
                return answered is null
                    ? []
                    :
                    [
                        .. answered.Select(
                            one => new SurfaceRefactorVerdict(one.Kind, one.Refused is null, one.Refused)
                        )
                    ];
            },
            (surface, verdicts) => surface.ShowRefactorings(requestId, verdicts),
            DescribeVerdicts
        );

    /// <summary>
    /// The log's line for a lightbulb's verdicts: how many apply, and each one withheld with the
    /// start of its reason, so a bulb that did not light can be explained from the log alone.
    /// </summary>
    private static string DescribeVerdicts(SurfaceRefactorVerdict[] verdicts)
    {
        if (verdicts.Length == 0)
        {
            return "no answer, so none offered";
        }

        static string Shortened(string text) => text.Length <= 90 ? text : text[..87] + "...";

        var withheld = verdicts
            .Where(one => !one.Applies)
            .Select(one => $"{one.Kind}: {Shortened(one.Refused ?? "refused")}")
            .ToArray();
        var applies = verdicts.Length - withheld.Length;

        return withheld.Length == 0
            ? $"{applies} of {verdicts.Length} apply"
            : $"{applies} of {verdicts.Length} apply; withheld {string.Join("; ", withheld)}";
    }

    /// <summary>
    /// The analyzer's rule catalog, fetched once per session.
    ///
    /// The catalog is a build-time table - it changes when the engine binary does and never
    /// otherwise - so the first asker pays the round trip and everyone after reads the cache.
    /// Null until the engine has answered once; a caller that gets null says "not yet", never
    /// "no rules".
    /// </summary>
    private sealed record LocalizedRuleCatalog(string Locale, EngineAnalysisRules Rules);

    private volatile LocalizedRuleCatalog? _analysisRuleCatalog;

    private async Task<EngineAnalysisRules?> AnalysisRuleCatalogAsync()
    {
        var wantedLocale = _settings.EffectiveLanguage;

        if (_analysisRuleCatalog is { } held && string.Equals(held.Locale, wantedLocale, StringComparison.Ordinal))
        {
            return held.Rules;
        }

        if (_analysis is not { } analysis)
        {
            return null;
        }

        var fetched = await analysis
            .RulesAsync(CancellationToken.None)
            .ConfigureAwait(false);

        if (fetched is not null && string.Equals(_settings.EffectiveLanguage, wantedLocale, StringComparison.Ordinal))
        {
            _analysisRuleCatalog = new LocalizedRuleCatalog(wantedLocale, fetched);
        }

        return fetched;
    }

    /// <summary>
    /// Changes one analyzer rule's severity FOR THIS MACHINE, from any entry point: the rules
    /// modal, the problems pane's menu, the lightbulb, and the xlide api all arrive here, so
    /// every one of them behaves identically and persists identically.
    ///
    /// Validated against the analyzer's own catalog before anything is written, because the
    /// engine IGNORES a disallowed override rather than failing - a caller who turned an
    /// error-severity rule "off" would see nothing change and nothing say why. The refusal
    /// happens here, in words, with the moves that ARE legal named.
    ///
    /// "default" clears the override. The change is saved to the settings file, handed to the
    /// analysis service, and a reanalysis is provoked so every open workbook's findings move.
    /// </summary>
    /// <returns>What happened, in words, for the route's reply and the page's notice.</returns>
    private string ApplyRuleSeverity(EngineAnalysisRules? catalog, string code, string severity)
    {
        var ruleCode = (code ?? string.Empty)
            .Trim()
            .ToLowerInvariant();
        var wanted = (severity ?? string.Empty)
            .Trim()
            .ToLowerInvariant();

        if (catalog is null)
        {
            return "the analysis engine is not up, so nothing was changed";
        }

        if (string.Equals(ruleCode, "*", StringComparison.Ordinal) && wanted == "default")
        {
            var existingCount = _settings.AnalysisRuleSeverityOverrides?.Count ?? 0;

            if (existingCount == 0)
            {
                return "All analyzer rules already stand at their defaults on this machine";
            }

            OnSettingsChanged(_settings with { AnalysisRuleSeverityOverrides = null });
            _analysis?.Reanalyse();
            Log.Info($"analysis: cleared {existingCount} rule override(s) for this machine");
            return $"Reset {existingCount} rule override{(existingCount == 1 ? "" : "s")} to defaults on this machine";
        }

        var rule = catalog.Rules.FirstOrDefault(
            one => string.Equals(one.Code, ruleCode, StringComparison.OrdinalIgnoreCase)
        );

        if (rule is null)
        {
            return $"'{ruleCode}' is not an analyzer rule; GET analysis lists them";
        }

        if (wanted is not ("default" or "off" or "warning" or "error" or "information"))
        {
            return $"'{wanted}' is not a severity; pass off, warning, error, information, "
                + "or default to clear the override";
        }

        if (wanted != "default" && !rule.Allowed.Contains(wanted, StringComparer.OrdinalIgnoreCase))
        {
            return rule.Allowed.Length == 0
                ? $"{rule.Code} cannot be changed: its default is {rule.DefaultSeverity} and the "
                    + "analyzer allows no override - most error rules mirror a VBE compile failure"
                : $"{rule.Code} cannot be '{wanted}'; the analyzer allows: " + string.Join(", ", rule.Allowed);
        }

        var overrides = new Dictionary<string, string>(
            _settings.AnalysisRuleSeverityOverrides ?? [],
            StringComparer.Ordinal
        );
        var stood = overrides.TryGetValue(rule.Code, out var previous) ? previous : null;

        if (wanted == "default")
        {
            if (stood is null)
            {
                return $"{rule.Code} already stands at its default ({rule.DefaultSeverity})";
            }

            overrides.Remove(rule.Code);
        }

        else
        {
            if (string.Equals(stood, wanted, StringComparison.Ordinal))
            {
                return $"{rule.Code} is already {wanted} on this machine";
            }

            overrides[rule.Code] = wanted;
        }

        OnSettingsChanged(_settings with { AnalysisRuleSeverityOverrides = overrides.Count > 0 ? overrides : null });

        // The findings on screen are about the OLD policy until a pass runs under the new one.
        _analysis?.Reanalyse();

        Log.Info(
            $"analysis: {rule.Code} -> "
                + $"{(wanted == "default" ? $"default ({rule.DefaultSeverity})" : wanted)} for this machine"
        );
        return wanted == "default"
            ? $"{rule.Code} is back to its default ({rule.DefaultSeverity}) on this machine"
            : $"{rule.Code} is {wanted} everywhere on this machine";
    }

    /// <summary>
    /// Answers a colouring request from the surface. Addressed by module name the way the outline
    /// is, not taken from the shown module: a split shows two at once and the editor colours both.
    /// </summary>
    private void OnSemanticTokensRequested(int requestId, string moduleName, string? projectDisplay)
    {
        var surface = _editorSurface;

        if (surface is null || _analysis is not { } analysis)
        {
            _editorSurface?.ShowSemanticTokens(requestId, [], failed: true);
            return;
        }

        var projectId = ProjectIdFromDisplay(projectDisplay);

        _ = Task.Run(async () =>
        {
            SurfaceSemanticToken[] tokens = [];
            var failed = false;

            try
            {
                using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
                var answered = await analysis
                    .SemanticTokensAsync(moduleName, projectId, deadline.Token)
                    .ConfigureAwait(false);

                if (answered is null)
                {
                    failed = true;
                }

                else
                {
                    tokens = [.. answered.Select(token => new SurfaceSemanticToken(token.Start, token.End, token.Type, token.Modifiers))];
                }
            }

            catch (Exception ex)
            {
                failed = true;
                Log.Info($"semanticTokens: {moduleName} failed ({ex.GetType().Name})");
            }

            surface.RunOnHostThread(() => surface.ShowSemanticTokens(requestId, tokens, failed));
        });
    }

    /// <summary>
    /// Analyses the shown module's text as typed, once the typing rests. This is what keeps the
    /// squiggles describing the text on screen rather than the text as of the last write-back:
    /// an error the developer deleted goes away on the next pause, not the next module write.
    /// The caret rides along so the engine holds back the transient complaints of the
    /// expression being typed. A result computed for text that has moved on is dropped - the
    /// keystroke that moved it has already scheduled the next pass.
    /// </summary>
    private void OnLiveAnalysisDue()
    {
        var surface = _editorSurface;
        var module = surface?.Module;
        var source = surface?.Text;

        if (surface is null || module is null || source is null)
        {
            return;
        }

        if (_inBreak)
        {
            RefreshBreakDebugStatus();
        }

        // The folder and comment tags the typed text names, on this same cadence (#23, #352).
        var liveProjectId = ProjectIdFromDisplay(surface.Project) ?? _shownProject;
        NoteTypedFolder(liveProjectId, module, source);
        NoteTypedTags(liveProjectId, module, source);

        if (_analysis is not { } analysis)
        {
            return;
        }

        // A full pass skipped during the typing runs once things go quiet.
        var now = Environment.TickCount64;

        if (_fullAnalysisDeferred && now - _lastFullAnalysis > FullAnalysisQuietMilliseconds)
        {
            _lastFullAnalysis = now;
            _fullAnalysisDeferred = false;
            analysis.Reanalyse();
        }

        var caretOffset = TextPositions.ToClampedOffset(source, surface.CaretLine, surface.CaretColumn);

        // Captured on the host thread now: the answer replaces this project's copy of the
        // module, never a same-named module in another workbook.
        var shownProject = _shownProject;
        bool SameHome(Finding finding) =>
            string.Equals(finding.Module, module, StringComparison.OrdinalIgnoreCase)
                && (finding.Project is null
                    || shownProject is null
                    || string.Equals(finding.Project, shownProject, StringComparison.OrdinalIgnoreCase));

        _ = Task.Run(
            async () =>
            {
                try
                {
                    using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(5));
                    var findings = await analysis
                        .DiagnoseLiveAsync(module, source, caretOffset, deadline.Token, shownProject)
                        .ConfigureAwait(false);

                    if (findings is null)
                    {
                        return;
                    }

                    Log.Info($"live: {module} -> {findings.Count} finding(s)");

                    surface.RunOnHostThread(
                        () =>
                        {
                            if (
                                surface.Module != module
                                || !string.Equals(_shownProject, shownProject, StringComparison.OrdinalIgnoreCase)
                                || (!ReferenceEquals(surface.Text, source) && surface.Text != source)
                            )
                            {
                                Log.Info($"live: {module} answer was for older text, dropped");
                                return;
                            }

                            // Unchanged findings are not republished: every publish redraws the panel
                            // and the tree, and most pauses change nothing.
                            var existing = _findings.Where(SameHome);

                            if (existing.SequenceEqual(findings))
                            {
                                return;
                            }

                            _findings =
                            [
                                .. _findings.Where(finding => !SameHome(finding)),
                                .. findings
                            ];
                            PublishMarkersToSurface();
                            PublishFindingsToSurface();
                        }
                    );
                }

                catch (Exception ex)
                {
                    Log.Info($"live: {module} failed ({ex.GetType().Name})");
                }
            }
        );
    }
}
