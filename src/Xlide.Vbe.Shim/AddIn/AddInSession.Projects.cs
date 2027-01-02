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
    /// <summary>Runs a command the developer chose from the toolbar.</summary>
    private void RunCommand(string name, string? project)
    {
        if (string.Equals(name, "unlockProject", StringComparison.Ordinal))
        {
            OpenNativeExplorerForUnlock(project);
            return;
        }

        if (string.Equals(name, "ignoreProject", StringComparison.Ordinal))
        {
            SetProjectIgnored(project, ignore: true);
            return;
        }

        if (string.Equals(name, "unignoreProject", StringComparison.Ordinal))
        {
            SetProjectIgnored(project, ignore: false);
            return;
        }

        if (string.Equals(name, "reanalyse", StringComparison.Ordinal))
        {
            ResyncFromModule();
            PublishProjects();

            if (_analysis is null)
            {
                StartAnalysis();
            }

            else
            {
                _analysis.ForceReanalyse();
            }

            return;
        }

        if (string.Equals(name, "switchToNativeVbe", StringComparison.Ordinal))
        {
            EnterNativeVbeMode();
            return;
        }

        if (string.Equals(name, "returnToXlide", StringComparison.Ordinal))
        {
            ExitNativeVbeMode();
            return;
        }

        if (string.Equals(name, "toggleNativeImmediate", StringComparison.Ordinal))
        {
            ToggleNativeImmediate();
            return;
        }

        if (string.Equals(name, "clearImmediate", StringComparison.Ordinal))
        {
            ClearNativeImmediate();
            return;
        }

        /*
         * A DIALOG RAISED FROM A WORKBOOK'S ROW IS ABOUT THAT WORKBOOK.
         *
         * References and Project Properties are the editor's OWN dialogs and they act on the
         * ACTIVE project - so the tree's menu opened whichever workbook happened to be in
         * front, whatever row was right-clicked, with nothing on screen to say so (the owner,
         * 2026-08-20: "it seems it's loading for the workbook for the active tab, no matter
         * which workbook i right click on"). The page now says which workbook it meant, and
         * the project is made active first, which is exactly what clicking that project in
         * the editor's own explorer would do before opening the same dialog.
         */
        if (project is { Length: > 0 })
        {
            ActivateProject(project);
        }

        // The designer's save callback: the RAW File Save, skipping the designer branch -
        // that branch is what asked the page to apply in the first place, and letting the
        // callback loop back into it would apply forever.
        if (string.Equals(name, "saveOnly", StringComparison.Ordinal))
        {
            ExecuteEditorCommand(VbeCommands.Command.Save, skipDesignerApply: true);
            return;
        }

        // F5's callback: the launch alone, no save. The native editor never saves on Run, and
        // the save that used to sit here was worse than a parity break: on a never-saved
        // workbook it raised the Save As dialog, the posted Run launched the form OVER it, the
        // dialog waited out the form's modal loop and appeared the moment the form closed, and
        // cancelling it then unwound two interleaved modal loops, which the editor did not
        // always survive (the owner, 2026-08-27: "it brings up a save as dialog... and if i
        // hit cancel it crashes"). What F5 must guarantee - the window that opens is the
        // document - is the APPLY, which already happened on the way here.
        if (string.Equals(name, "runOnly", StringComparison.Ordinal))
        {
            ExecuteEditorCommand(VbeCommands.Command.Run, skipDesignerApply: true);
            return;
        }

        var command = VbeCommands.ForName(name);

        if (command == 0)
        {
            Log.Info($"command: '{name}' is not one of ours");
            return;
        }

        // A BUTTON THAT DID NOTHING SAYS SO.
        //
        // The editor disables its own commands by state - Reset unless something is stopped,
        // Break unless something is running - and this discarded that answer, so pressing a
        // button the editor would not honour looked exactly like pressing one it did. The strip
        // draws Reset enabled whatever the host thinks, so the developer clicks, nothing happens,
        // and nothing anywhere says why (the owner, 2026-08-23, pointing at Reset on a project
        // stopped in an Enum: "I think you'd need to trigger this" - it had been pressed, and it
        // had been refused, silently).
        //
        // Noticing costs one line and is the difference between a product that will not do
        // something and a product that appears broken.
        var forceEditorCaret = string.Equals(name, "addWatchAtCursor", StringComparison.Ordinal);
        var outcome = ExecuteEditorCommand(command, forceEditorCaret: forceEditorCaret);

        if (!outcome.Ran)
        {
            Log.Info($"command: the strip's '{name}' was refused ({outcome.Detail})");

            if (RefusalWords(name, command, outcome.Detail) is { } words)
            {
                _editorSurface?.Notify(words);
            }
        }
    }

    /// <summary>
    /// What a refused command says on screen, or null when the refusal has already said it.
    ///
    /// The detail is written for the api and the log: "currently disabled - all 1 control(s)
    /// carrying it are greyed (Menu Bar)" names the mechanism, which is what a script needs
    /// and what a person does not. It was being shown whole, under the command's internal
    /// name (the owner, 2026-12-05). A person is told what did not happen, in the button's
    /// own words, and the mechanism stays in the log.
    ///
    /// Compile has a sentence of its own, because its one common refusal is not a fault: the
    /// editor greys Compile once the project is compiled, so a second press of the button or
    /// the key read as the command being broken.
    /// </summary>
    private string? RefusalWords(string name, int command, string detail)
    {
        // Paths that explain themselves put their own sentence up before returning, and a
        // second notice here would replace it with a worse one.
        if (
            detail.Contains("DESIGN MODE", StringComparison.Ordinal)
            || detail.StartsWith("Code changes have not reached VBA", StringComparison.Ordinal)
            || detail.StartsWith("the cursor is not inside a procedure", StringComparison.Ordinal)
        )
        {
            return null;
        }

        var label = CommandLabel(name);

        if (!detail.StartsWith("currently disabled", StringComparison.Ordinal))
        {
            return $"{label} did not run: {detail}.";
        }

        if (command is VbeCommands.Command.CallStack or VbeCommands.Command.EditWatch or VbeCommands.Command.QuickWatch)
        {
            return null;
        }

        if (command == VbeCommands.Command.Compile && !_inBreak)
        {
            return "Nothing to compile. The project is already compiled.";
        }

        return _inBreak ? $"{label} is not available while code is stopped." : $"{label} is not available right now.";
    }

    /// <summary>A command's name as a person reads it: `stepInto` is "Step into".</summary>
    private static string CommandLabel(string name)
    {
        var words = new System.Text.StringBuilder(name.Length + 4);

        foreach (var letter in name)
        {
            if (char.IsUpper(letter) && words.Length > 0)
            {
                words
                    .Append(' ')
                    .Append(char.ToLowerInvariant(letter));
            }

            else
            {
                words.Append(words.Length == 0 ? char.ToUpperInvariant(letter) : letter);
            }
        }

        return words.ToString();
    }

    /// <summary>
    /// Issues Reset for a break this product's own evaluation caused, off the host thread.
    ///
    /// OFF IT, deliberately. The caller is a poll tick ON the host thread, and Reset raises a
    /// confirmation whose message loop is that same thread - so issuing it inline would park the
    /// tick inside a modal and there would be nothing left to answer it. The command is marshalled
    /// back instead, from a pool thread that stays free, which is the shape the immediate route's
    /// own long note arrived at: the door's thread issues, the host thread pumps, the frame
    /// unwinds.
    ///
    /// The confirmation is answered by the expectation's own watcher, which is why that had to
    /// start answering rather than only choosing.
    /// </summary>
    private void ClearOurOwnBreak()
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        _ = System.Threading.Tasks.Task.Run(
            () =>
            {
                try
                {
                    using (Diagnostics.DialogWatch.ExpectingConfirmation(6000))
                    {
                        surface.RunOnHostThread(() => ExecuteEditorCommand(VbeCommands.Command.Reset));

                        // WAITED ON THE POLLED FLAG, not on ProjectModeNow. That reads the project
                        // over COM, and this is a pool thread: an apartment-bound object touched from
                        // the wrong thread is how this product has killed Excel before, and it does
                        // not fail politely. The poll owns the host thread and publishes what it saw;
                        // reading its bool from here is free and safe.
                        var backBy = Environment.TickCount64 + 5000;

                        while (Environment.TickCount64 < backBy && _inBreak)
                        {
                            System.Threading.Thread.Sleep(100);
                        }
                    }

                    // SAID ON SCREEN, not only in the log. This clears a stop without being asked,
                    // which is right when the stop is ours and nothing of the developer's is on the
                    // stack - but a state that changes by itself and says nothing is the shape of
                    // every silent thing found today. If the discrimination is ever wrong, the person
                    // it is wrong for should be able to see what happened rather than wonder.
                    if (!_inBreak)
                    {
                        Log.Info("debug: the compile-error break is cleared; the project is back in design mode");
                        surface.RunOnHostThread(
                            () => surface.Notify(
                                "The compile error stopped the project, so it was reset. "
                                    + "Nothing had run, so nothing was lost."
                            )
                        );
                    }

                    else
                    {
                        Log.Info("debug: the compile-error break would NOT clear; press Reset in the editor");
                    }
                }

                catch (Exception ex)
                {
                    Log.Info($"debug: clearing our own break failed ({ex.GetType().Name}: {ex.Message})");
                }
            }
        );
    }

    /// <summary>Returns true when VBE's ActiveVBProject already has identity <paramref name="projectId"/>.</summary>
    private bool IsActiveVbeProject(string projectId)
    {
        try
        {
            using var activeProject = _editor.GetObject("ActiveVBProject");
            return activeProject is not null
                && string.Equals(
                    ProjectReader.Identity(activeProject).Id,
                    projectId,
                    StringComparison.OrdinalIgnoreCase
                );
        }

        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>
    /// Makes one open file's project the editor's active one, so a command that acts on the
    /// ACTIVE project acts on the file the developer named. Answers whether it moved; a name
    /// nothing answers to is logged and the command runs where it would have run anyway,
    /// because refusing to open a dialog at all would be the worse of the two wrongs.
    /// </summary>
    private bool ActivateProject(string display)
    {
        try
        {
            using var wanted = FindProjectByDisplayName(display);

            if (wanted is null)
            {
                Log.Info($"command: no open file called {display}; the active project stands");
                return false;
            }

            _editor.SetObject("ActiveVBProject", wanted);
            return true;
        }

        catch (Exception ex)
        {
            Log.Warn($"command: {display} could not be made active, {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Aims VBE7's <c>ActiveCodePane</c> and selection for <c>AddWatch</c> or <c>QuickWatch</c>
    /// and synchronously restores the paused Break-Mode pane and selection once the modal dialog
    /// returns (#636).
    /// </summary>
    private WatchPaneRestoreScope? PreparePaneForWatchCommand(int command, bool inBreakNow, bool forceEditorCaret)
    {
        if (!inBreakNow)
        {
            SyncCaretToPane(useSelection: true, preserveBreakSelection: false);
            return null;
        }

        string? savedModule = null;
        string? savedProjectId = null;
        int s0 = 0, s1 = 0, s2 = 0, s3 = 0;

        try
        {
            using var activePane = _editor.GetObject("ActiveCodePane");

            if (activePane is not null)
            {
                Span<int> was = stackalloc int[4];
                activePane.InvokeInt32s("GetSelection", was);
                s0 = was[0];
                s1 = was[1];
                s2 = was[2];
                s3 = was[3];

                using var activeMod = activePane.GetObject("CodeModule");
                using var activeComp = activeMod?.GetObject("Parent");
                savedModule = activeComp?.GetString("Name");
                using var activeColl = activeComp?.GetObject("Collection");
                using var activeProj = activeColl?.GetObject("Parent");
                savedProjectId = activeProj is null ? null : ProjectReader.Identity(activeProj).Id;
            }
        }

        catch
        {
            // Best-effort snapshot; restore below is guarded.
        }

        var restoreScope = savedModule is not null && s0 >= 1
            ? new WatchPaneRestoreScope(this, savedModule, savedProjectId, s0, s1, s2, s3)
            : null;

        try
        {
            var surface = _editorSurface;
            var hasSurfaceSelection = surface is not null
                && (surface.CaretLine != surface.CaretEndLine || surface.CaretColumn != surface.CaretEndColumn);
            var (pausedModule, pausedProjectId, pausedProcedure, pausedLine) = ResolveActivePausedWatchFrame();

            var useSurfaceCaret = command == VbeCommands.Command.QuickWatch
                || forceEditorCaret
                || hasSurfaceSelection
                || IsSurfaceCaretInPausedProcedure(surface, pausedModule, pausedProjectId, pausedProcedure);

            if (useSurfaceCaret && surface?.Module is { } surfModule)
            {
                using var targetPane = FindCodePane(surfModule, _shownProject);

                if (targetPane is not null)
                {
                    ActivatePaneIfDifferent(targetPane, surfModule, _shownProject);
                    var startLine = MapSurfaceLineToNativeIfDeferred(
                        _shownProject,
                        surface.Project,
                        surfModule,
                        surface.CaretLine
                    );
                    var endLine = MapSurfaceLineToNativeIfDeferred(
                        _shownProject,
                        surface.Project,
                        surfModule,
                        surface.CaretEndLine
                    );
                    var (vbeStartCol, vbeEndCol) = ToVbeByteSelection(
                        targetPane,
                        startLine,
                        surface.CaretColumn,
                        endLine,
                        surface.CaretEndColumn
                    );
                    targetPane.Invoke("SetSelection", startLine, vbeStartCol, endLine, vbeEndCol);
                }
            }

            else if (pausedModule is not null && pausedLine >= 1)
            {
                // Watch panel `+ Add` with no editor selection while the reading caret is outside
                // the paused procedure: anchor VBE7's ActiveCodePane at column 1 of the paused
                // frame's line so Add Watch defaults Context to the paused procedure (#636).
                using var pausedPane = FindCodePane(pausedModule, pausedProjectId ?? _shownProject);

                if (pausedPane is not null)
                {
                    ActivatePaneIfDifferent(pausedPane, pausedModule, pausedProjectId ?? _shownProject);
                    pausedPane.Invoke("SetSelection", pausedLine, 1, pausedLine, 1);
                }
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"watch: could not aim pane before watch dialog ({ex.Message})");
        }

        return restoreScope;
    }

    private (string? Module, string? ProjectId, string? Procedure, int Line) ResolveActivePausedWatchFrame()
    {
        if (_callStackFrames.Count > 0)
        {
            var idx = Math.Clamp(_breakStop.ViewingFrameIndex, 0, _callStackFrames.Count - 1);
            var frame = _callStackFrames[idx];
            var nativeLine = idx < _callStackNativeLines.Count
                && _callStackNativeLines[idx] is { } nl and >= 1 ? nl : (frame.Line ?? 0);

            if (!string.IsNullOrWhiteSpace(frame.Module))
            {
                var frameProjId = !string.IsNullOrWhiteSpace(frame.Project)
                    ? ProjectIdFromDisplay(frame.Project)
                    : (_breakStop.TrueStop?.ProjectId ?? _shownProject);
                var line = nativeLine >= 1
                    ? nativeLine
                    : ResolveProcedureStartLine(frame.Module, frameProjId, frame.Procedure);
                return (frame.Module, frameProjId, frame.Procedure, line);
            }
        }

        if (_breakStop.TrueStop is { } stop)
        {
            var proc = _breakStop.TrueStopProcedure;

            if (string.IsNullOrWhiteSpace(proc))
            {
                proc = ReadProcedureOfNativeLine(stop.Module, stop.ProjectId ?? _shownProject, stop.Line);
            }

            return (stop.Module, stop.ProjectId ?? _shownProject, proc, stop.Line);
        }

        return (null, null, null, 0);
    }

    private bool IsSurfaceCaretInPausedProcedure(
        EditorSurface? surface,
        string? pausedModule,
        string? pausedProjectId,
        string? pausedProcedure
    )
    {
        if (
            surface?.Module is not { } surfModule
            || string.IsNullOrWhiteSpace(pausedModule)
            || string.IsNullOrWhiteSpace(pausedProcedure)
            || !string.Equals(surfModule, pausedModule, StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        if (
            _shownProject is not null
            && pausedProjectId is not null
            && !string.Equals(_shownProject, pausedProjectId, StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        var nativeLine = MapSurfaceLineToNativeIfDeferred(
            _shownProject,
            surface.Project,
            surfModule,
            surface.CaretLine
        );
        var caretProc = ReadProcedureOfNativeLine(surfModule, _shownProject, nativeLine);
        return !string.IsNullOrWhiteSpace(caretProc)
            && string.Equals(caretProc, pausedProcedure, StringComparison.OrdinalIgnoreCase);
    }

    private string? ReadProcedureOfNativeLine(string moduleName, string? projectId, int nativeLine)
    {
        if (nativeLine < 1)
        {
            return null;
        }

        try
        {
            using var comp = FindComponent(moduleName, projectId, out _);
            using var codeMod = comp?.GetObject("CodeModule");
            return codeMod
                ?.CallToString("ProcOfLine", nativeLine, 0)
                ?.Trim();
        }

        catch
        {
            return null;
        }
    }

    private int ResolveProcedureStartLine(string moduleName, string? projectId, string? procedureName)
    {
        if (string.IsNullOrWhiteSpace(procedureName))
        {
            return 0;
        }

        try
        {
            using var comp = FindComponent(moduleName, projectId, out _);
            var source = comp is null ? null : ProjectReader.ReadSource(comp);

            if (string.IsNullOrEmpty(source))
            {
                return 0;
            }

            var escaped = Regex.Escape(procedureName.Trim());
            var pattern = new Regex(
                $@"^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+{escaped}\b",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
            );
            var lines = source.Split('\n');

            for (var i = 0; i < lines.Length; i++)
            {
                if (pattern.IsMatch(lines[i]))
                {
                    return i + 1;
                }
            }
        }

        catch
        {
            // Fall through to 0.
        }

        return 0;
    }

    private void ActivatePaneIfDifferent(DispatchObject pane, string moduleName, string? projectId)
    {
        var matchesActive = false;
        using var activePane = _editor.GetObject("ActiveCodePane");

        if (activePane is not null)
        {
            using var activeMod = activePane.GetObject("CodeModule");
            using var activeComp = activeMod?.GetObject("Parent");
            var activeName = activeComp?.GetString("Name");
            using var activeColl = activeComp?.GetObject("Collection");
            using var activeProj = activeColl?.GetObject("Parent");
            var activeProjId = activeProj is null ? null : ProjectReader.Identity(activeProj).Id;
            matchesActive = string.Equals(activeName, moduleName, StringComparison.OrdinalIgnoreCase)
                && (projectId is null || string.Equals(activeProjId, projectId, StringComparison.OrdinalIgnoreCase));
        }

        if (!matchesActive)
        {
            pane.Invoke("Show");
            _editor.SetObject("ActiveCodePane", pane);
            ScheduleReclaimStolenFocus();
        }
    }

    private sealed class WatchPaneRestoreScope(
        AddInSession session,
        string module,
        string? projectId,
        int startLine,
        int startCol,
        int endLine,
        int endCol
    ) : IDisposable
    {
        private bool _disposed;

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;

            if (!session._inBreak || session.EffectiveProjectMode() != BreakMode)
            {
                return;
            }

            try
            {
                using var pane = session.FindCodePane(module, projectId ?? session._shownProject);

                if (pane is not null)
                {
                    session.ActivatePaneIfDifferent(pane, module, projectId ?? session._shownProject);
                    pane.Invoke("SetSelection", startLine, startCol, endLine, endCol);
                }
            }

            catch
            {
                // Module or line changed while the modal was open.
            }
        }
    }

    /// <summary>Puts the native pane's caret (or selection) where the surface's caret is.</summary>
    private void SyncCaretToPane(bool useSelection = false, bool preserveBreakSelection = false)
    {
        var surface = _editorSurface;

        if (surface?.Module is not { } module)
        {
            return;
        }

        try
        {
            using var pane = FindCodePane(module, _shownProject);

            if (pane is null)
            {
                return;
            }

            if (!_inBreak)
            {
                var matchesActive = false;
                using var activePane = _editor.GetObject("ActiveCodePane");

                if (activePane is not null)
                {
                    using var activeMod = activePane.GetObject("CodeModule");
                    using var activeComp = activeMod?.GetObject("Parent");
                    var activeName = activeComp?.GetString("Name");
                    using var activeColl = activeComp?.GetObject("Collection");
                    using var activeProj = activeColl?.GetObject("Parent");
                    var activeProjId = activeProj is null ? null : ProjectReader.Identity(activeProj).Id;
                    matchesActive = string.Equals(activeName, module, StringComparison.OrdinalIgnoreCase)
                        && (_shownProject is null
                            || string.Equals(activeProjId, _shownProject, StringComparison.OrdinalIgnoreCase));
                }

                if (!matchesActive)
                {
                    pane.Invoke("Show");
                    _editor.SetObject("ActiveCodePane", pane);
                    ScheduleReclaimStolenFocus();
                }
            }

            if (preserveBreakSelection && _inBreak && _selectionToPutBack is null)
            {
                Span<int> was = stackalloc int[4];
                pane.InvokeInt32s("GetSelection", was);

                if (was[0] >= 1)
                {
                    _selectionToPutBack = (module, was[0], was[1], was[2], was[3]);
                    UpdatePolling();
                }
            }

            var startLine = MapSurfaceLineToNativeIfDeferred(_shownProject, surface.Project, module, surface.CaretLine);
            var rawEndLine = useSelection ? surface.CaretEndLine : surface.CaretLine;
            var endLine = MapSurfaceLineToNativeIfDeferred(_shownProject, surface.Project, module, rawEndLine);
            var endColumn = useSelection ? surface.CaretEndColumn : surface.CaretColumn;
            var (vbeStartColumn, vbeEndColumn) = ToVbeByteSelection(
                pane,
                startLine,
                surface.CaretColumn,
                endLine,
                endColumn
            );
            pane.Invoke("SetSelection", startLine, vbeStartColumn, endLine, vbeEndColumn);
            RecordHostCaretBaselineFromActivePane();
        }

        catch (Exception ex)
        {
            Log.Error($"caret: could not be moved to {module}({surface.CaretLine},{surface.CaretColumn})", ex);
        }
    }

    private static string? ReadCodeModuleLine(DispatchObject? codeModule, int lineNumber)
    {
        if (codeModule is null || lineNumber < 1)
        {
            return null;
        }

        try
        {
            var lineCount = codeModule.GetInt32("CountOfLines");

            if (lineNumber > lineCount)
            {
                return null;
            }

            return codeModule.GetStringIndexed("Lines", lineNumber, 1);
        }

        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Converts 1-based UTF-16 character selection columns (Monaco / XLIDE UI) to 1-based ANSI
    /// byte columns expected by VBE7's <c>CodePane.SetSelection</c> (#546).
    /// </summary>
    private static (int StartColumn, int EndColumn) ToVbeByteSelection(
        DispatchObject pane,
        int startLine,
        int startCharColumn,
        int endLine,
        int endCharColumn
    )
    {
        if (startCharColumn <= 1 && endCharColumn <= 1)
        {
            return (Math.Max(1, startCharColumn), Math.Max(1, endCharColumn));
        }

        try
        {
            using var codeModule = pane.GetObject("CodeModule");
            var encoding = Xlide.Vbe.Core.Vba.AnsiText.For((int)Win32.GetACP());
            var startLineText = ReadCodeModuleLine(codeModule, startLine);
            var endLineText = endLine == startLine ? startLineText : ReadCodeModuleLine(codeModule, endLine);
            return (
                VbeColumnEncoding.CharColumnToByteColumn(startLineText, startCharColumn, encoding),
                VbeColumnEncoding.CharColumnToByteColumn(endLineText, endCharColumn, encoding)
            );
        }

        catch (Exception)
        {
            return (Math.Max(1, startCharColumn), Math.Max(1, endCharColumn));
        }
    }

    /// <summary>
    /// Converts 1-based ANSI byte columns returned by VBE7's <c>CodePane.GetSelection</c> to
    /// 1-based UTF-16 character columns for Monaco / XLIDE UI (#546).
    /// </summary>
    private static (int StartColumn, int EndColumn) FromVbeByteSelection(
        DispatchObject? codeModule,
        int startLine,
        int startByteColumn,
        int endLine,
        int endByteColumn
    )
    {
        if (startByteColumn <= 1 && endByteColumn <= 1)
        {
            return (Math.Max(1, startByteColumn), Math.Max(1, endByteColumn));
        }

        try
        {
            var encoding = Xlide.Vbe.Core.Vba.AnsiText.For((int)Win32.GetACP());
            var startLineText = ReadCodeModuleLine(codeModule, startLine);
            var endLineText = endLine == startLine ? startLineText : ReadCodeModuleLine(codeModule, endLine);
            return (
                VbeColumnEncoding.ByteColumnToCharColumn(startLineText, startByteColumn, encoding),
                VbeColumnEncoding.ByteColumnToCharColumn(endLineText, endByteColumn, encoding)
            );
        }

        catch (Exception)
        {
            return (Math.Max(1, startByteColumn), Math.Max(1, endByteColumn));
        }
    }

    /// <summary>Reads a module's text and hands it to the surface, with its squiggles.</summary>
    private void ShowModuleInSurface(string component, string? projectId = null)
    {
        if (IsEphemeralComponent(component))
        {
            return;
        }

        using var found = FindComponent(component, projectId, out var owner);

        if (found is null)
        {
            return;
        }

        var source = ProjectReader.ReadSource(found);

        if (source is null)
        {
            return;
        }

        // What "shown" means from here on: bare names arriving from the page resolve to this
        // project first, and markers for a same-named module elsewhere stay off this surface.
        // The analysis service hears it too, so completions, hover, and live text for a shared
        // name address the workbook actually on screen.
        var movedFile = !string.Equals(_shownProject, owner, StringComparison.OrdinalIgnoreCase);
        _shownProject = owner;

        if (_analysis is not null)
        {
            _analysis.PreferredProject = owner;
            _analysis.NoteProjectWantedForSymbols(owner);
        }

        // THE TESTS PANE SPEAKS FOR THE FILE THE DEVELOPER IS IN, so it has to hear when that
        // changes. Which files the pane lists is decided by `Shown()`, and one of its three rules
        // is "the file being worked in, even with nothing to say" - so moving between workbooks
        // changes the list, the install chip's answer, and whether the file select appears at all.
        // Nothing published for it. Every read of the `tests` route was correct and the PANE was
        // whatever the last install or refresh left behind: with DebugFixture and TwinFixture open
        // and TwinFixture on screen, the route answered both files and "missing" while the pane
        // still drew one file and a green "XlideAssert Installed" from 36 minutes earlier
        // (2026-08-21, the owner's report).
        //
        // Only when the FILE moves. Switching modules inside one workbook changes nothing the
        // pane shows, and this is on the path every tab change takes.
        if (movedFile)
        {
            if (HasCachedTestsFor(owner))
            {
                _editorSurface?.ShowTests(TestsSnapshotCached());
            }

            else
            {
                PublishTests();
            }
        }

        // A project the engine has never been seeded with - a workbook just opened or created.
        // Nothing else would ask for the pass: only this session's own writes call Reanalyse,
        // which is how an externally added workbook stayed unanalysed forever. Gated, because
        // a new workbook shows two panes in quick succession and the first pass has not had
        // time to make the project known before the second show asks.
        EnsureProjectKnownForSymbols(owner, component);

        // Opening a module also selects it, the way the editor's own tree behaves.
        _propertiesTarget = component;
        _propertiesProject = owner;
        _propertiesControl = null;

        var display = DisplayFromProjectId(owner);
        var written = WrittenKey(component, display);
        var toldBefore = _writtenModules.TryGetValue(written, out var already) ? already : null;
        _writtenModules[written] = source;
        SeedSavedBaselineIfAbsent(display, component, source);
        _editorSurface?.Show(component, display, source);

        if (_deferredBreakpointRestores.Count > 0)
        {
            var toResume = new List<(string Component, string? ProjectId, int Line)>();

            for (var i = 0; i < _deferredBreakpointRestores.Count; i++)
            {
                var entry = _deferredBreakpointRestores[i];

                if (
                    string.Equals(entry.Component, component, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase)
                )
                {
                    toResume.Add(entry);
                }
            }

            if (toResume.Count > 0)
            {
                _deferredBreakpointRestores.RemoveAll(
                    entry => string.Equals(entry.Component, component, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(entry.ProjectId, owner, StringComparison.OrdinalIgnoreCase)
                );

                foreach (var entry in toResume.OrderBy(e => e.Line))
                {
                    _pendingBreakpointRestores.Enqueue(entry);
                }

                UpdatePolling();
            }
        }

        // The engine's live copy starts from what is being shown; the keystrokes stream from
        // here as edits.
        //
        // ONLY WHEN IT HAS MOVED. This sent the module's whole text on EVERY activation, so
        // clicking a tab handed the engine a megabyte and a half of text it already had and made
        // it re-parse the module from scratch - with the pipe serving one call at a time, every
        // other request queued behind that. Switching to a 64,802-line tab froze the editor for
        // two to three seconds, reported twice by the owner (2026-08-21); the same switch is
        // under a tenth of that when the text has not changed. The surface's own Show above
        // already worked this way, and posts nothing when the page's copy matches.
        //
        // And not when the surface mirrors it: Show above has told the engine whatever the
        // surface took, and the surface's copy, unwritten edits included, is the one it mirrors.
        if (
            !string.Equals(toldBefore, source, StringComparison.Ordinal) && _editorSurface?.Mirrors(component, display)
            != true
        )
        {
            _analysis?.NotifyLiveText(component, source, null);
        }

        Log.Info($"editor surface: showing {component}, {source.Length} character(s)");

        // A hold belongs to the module it began in; the switch is the caret leaving the line.
        _ = _activeLineHold.Release();

        // The findings for this module were computed before it was opened, so they are applied here
        // rather than waiting for the next analysis pass.
        PublishMarkersToSurface();
        PublishFindingsToSurface();
        PublishBreakpoints();
        PublishProperties();
    }

    /// <summary>The mode the title last reported, so a refresh costs no COM call.</summary>
    private string? _titleMode = "design";

    /// <summary>
    /// Workbook display names by project id, filled where the tree already walks every project.
    ///
    /// The title bar needs the workbook on every tab switch, and a tab switch can cross workbooks.
    /// Reading it from the debugger's tick cached the WRONG one: the module updated on each switch
    /// and the workbook did not, so a tab in the other workbook was labelled with the first one's
    /// name (2026-08-07). Deriving it from the id instead spells it "debugfixture.xlsm", because
    /// the id is a lowercased path.
    /// </summary>
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> _projectNames = new(
        StringComparer.OrdinalIgnoreCase
    );
    private readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> _projectVbaNames = new(
        StringComparer.OrdinalIgnoreCase
    );
    private readonly Dictionary<nint, (
        string ProjectId,
        string Display,
        bool HadSavedPath,
        bool TearingDown
    )> _projectComIdentities = [];
    private readonly Dictionary<string, bool?> _lastPublishedSavedByDisplay = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, bool> _lastPublishedDirtyByDoc = new(StringComparer.Ordinal);

    /// <summary>
    /// Puts the current workbook, module and mode on the title bar.
    ///
    /// CALLED WHEREVER THE SHOWN MODULE CHANGES, not only from the tick that reads the mode. It
    /// lived on that tick alone at first and the title lagged a tab behind: switching modules left
    /// the previous one's name on the window until something else made the session poll, and the
    /// poll stops when the editor is idle, which is exactly when somebody is reading the title.
    ///
    /// NOT A POLL of its own, and it must not become one. The mode and the workbook are cached
    /// from the tick that already had to read them for the debugger; the module comes off the
    /// surface; and Apply writes only when the composed caption differs from what is up. So
    /// hanging this on the tab strip's publish, which is an event, costs a few string comparisons
    /// and no round trip to the editor.
    ///
    /// APPLY IS THE ONLY COMPARISON, and this must not grow another. It had one: a guard here that
    /// returned early when the mode, workbook and module all matched what was last written. That
    /// compares our record of the caption against our record of the caption, and the thing it has
    /// to notice is the HOST rewriting the window underneath us - which changes neither.
    ///
    /// Pressing Reset twice was enough. The first press leaves break, the mode changes, the guard
    /// lets it through. The second press does nothing to the execution state and everything to the
    /// caption: the editor rewrites the window as "Microsoft Visual Basic for Applications", the
    /// mode is still design, the module is still the same, and the guard sent the refresh home. The
    /// product's name was off its own window until the next tab switch (measured 2026-08-09: three
    /// polls ran in that state, each one calling this, each one returning early).
    ///
    /// Apply compares against what the window ACTUALLY READS, which is the only comparison that can
    /// see that happen, and it writes only on a difference, so this cannot chase its own tail.
    /// </summary>
    private void RefreshWindowTitle()
    {
        if (_hostChrome is not { } chrome)
        {
            return;
        }

        string? shown;
        string? projectId;

        if (_activeDesignerTab is { } activeDesign)
        {
            var designTag = HostTitleText("ui.vbide.native.tabSuffix.design", "Design");
            shown = $"{activeDesign.Module} [{designTag}]";
            projectId = activeDesign.ProjectId;
        }

        else if (_activeHistoryTab is { } activeHist)
        {
            shown = $"{activeHist.Module} @ {activeHist.Short}";
            projectId = activeHist.ProjectId;
        }

        else if (_activePqTab is { } activePq)
        {
            shown = $"{activePq.QueryName} [PQ]";
            projectId = activePq.ProjectId;
        }

        else
        {
            shown = _editorSurface?.Module;
            projectId = _shownProject;
        }

        // The workbook comes from the SHOWN project, read now, for the same reason the module
        // does: a tab switch can cross workbooks, and a cached one labels the new tab with the old
        // workbook's name. Cased from the map when it is known, since the id is a lowercased path.
        var workbook = projectId is { Length: > 0 } id && _projectNames.TryGetValue(id, out var cased)
            ? cased
            : DisplayFromProjectId(projectId);

        chrome.Mode = _titleMode switch
        {
            "running" => HostTitleText("ui.vbide.native.mode.running", "running"),
            "break" => HostTitleText("ui.vbide.native.mode.break", "break"),
            "design" => HostTitleText("ui.vbide.native.mode.design", "design"),
            _ => _titleMode
        };
        chrome.Workbook = workbook;
        chrome.Module = shown;
        chrome.Apply();
    }

    private void PublishModules()
    {
        // Timed because this runs on every poll tick and its cost was asserted rather than
        // measured (the audit's B23). Microseconds, because the unchanged pass sits under a
        // millisecond and the sample ring drops zeros; perf().publishUs serves the figures.
        var publishTimer = System.Diagnostics.Stopwatch.StartNew();

        try
        {
            PublishModulesCore();
        }

        finally
        {
            PerfCounters.Publish(publishTimer.Elapsed.Ticks / 10);
        }
    }

    private void PublishModulesCore()
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        // A refusing collection changes nothing: the strip keeps its last picture and the
        // tracker's recovery republishes it.
        if (ReadOpenModules(out var sawUnindexedProject) is { } modules)
        {
            // Saving a never-saved workbook (Save As) changes its VBProject identity from a COM
            // handle (`vbaproject#...`) to its new file path without changing component counts.
            // Refresh the project map before building the strip so the new display name and
            // saved state resolve immediately instead of stranding stale names (#658).
            if (sawUnindexedProject)
            {
                PublishProjects();

                if (_shownProject is { Length: > 0 } && !_projectNames.ContainsKey(_shownProject))
                {
                    if (ActivePaneSelection() is { ProjectId: { Length: > 0 } activeProjId })
                    {
                        _shownProject = activeProjId;
                    }
                }

                if (ReadOpenModules(out _) is { } refreshedModules)
                {
                    modules = refreshedModules;
                }
            }

            // Whether anything was live is read BEFORE the prune empties the table: the
            // empty-workspace branch below is what tells the page, and pruning first would
            // leave nothing for its condition to see.
            var hadDocuments = surface.OpenDocuments.Count > 0;

            // Documents follow the pane list both ways: one closed natively leaves the table
            // (its unwritten edits flushed on the way out), and the page prunes its models
            // from the same published list.
            surface.PruneDocuments([.. modules.Select(m => (m.Name, m.Project))]);

            // Designer tabs join the same strip. Pruned here only of closed WORKBOOKS (their
            // project id is no longer in _projectNames); a form removed while its tab stands is
            // collected lazily, when the tab's next markup request answers "no component".
            _designerTabs.RemoveAll(tab => !_projectNames.ContainsKey(tab.ProjectId));

            if (_designerFingerprints.Count > 0)
            {
                var liveFpKeys = _designerTabs
                    .Select(tab => DesignerFingerprintKey(tab.ProjectId, tab.Module))
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);

                foreach (var fpKey in _designerFingerprints.Keys
                    .Where(k => !liveFpKeys.Contains(k))
                    .ToArray())
                {
                    _designerFingerprints.Remove(fpKey);
                }
            }

            if (_designerMarkupPublished.Count > 0 || _deferredDesignerMarkup.Count > 0)
            {
                var liveDesignerProjectKeys = _projectNames.Keys
                    .Concat(_projectNames.Values)
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);

                foreach (var pubKey in _designerMarkupPublished.ToArray())
                {
                    var sep = pubKey.IndexOf('\0', StringComparison.Ordinal);

                    if (sep > 0 && !liveDesignerProjectKeys.Contains(pubKey[..sep]))
                    {
                        _designerMarkupPublished.Remove(pubKey);
                    }
                }

                foreach (var defKey in _deferredDesignerMarkup.Keys.ToArray())
                {
                    var sep = defKey.IndexOf('\0', StringComparison.Ordinal);

                    if (sep > 0 && !liveDesignerProjectKeys.Contains(defKey[..sep]))
                    {
                        _deferredDesignerMarkup.Remove(defKey);
                    }
                }
            }

            if (_activeDesignerTab is { } held && !_designerTabs.Contains(held))
            {
                _activeDesignerTab = null;
            }

            // Past-version tabs go with their workbook the same way.
            _historyTabs.RemoveAll(tab => !_projectNames.ContainsKey(tab.ProjectId));

            if (_activeHistoryTab is { } heldHistory && !_historyTabs.Contains(heldHistory))
            {
                _activeHistoryTab = null;
            }

            // Power Query code tabs go with their workbook the same way.
            _pqTabs.RemoveAll(tab => !_projectNames.ContainsKey(tab.ProjectId));

            if (_activePqTab is { } heldPq && !_pqTabs.Contains(heldPq))
            {
                _activePqTab = null;
            }

            // A NATIVE move takes the active slot back: the developer clicked a code pane, or
            // an activation landed one. Only a move TO A PANE counts - a transition to no
            // module at all is a pane closing or an empty workspace, and treating it as focus
            // stripped a designer tab of the slot in the very publish that granted it, which
            // is how a designer tab opened over an empty workspace stood inactive and unshown
            // (2026-08-13, the second face of "clicking back does not activate").
            var nativeActive = (surface.Module, _shownProject);

            if (nativeActive != _lastNativeActive)
            {
                _lastNativeActive = nativeActive;

                if (nativeActive.Item1 is not null)
                {
                    _activeDesignerTab = null;
                    _activeHistoryTab = null;
                    _activePqTab = null;
                }
            }

            // Refresh the title bar AFTER pruning closed workbooks and reconciling native focus
            // so active Power Query, Designer, and History tabs show the right workbook and name.
            RefreshWindowTitle();

            // Closing the LAST pane leaves the surface holding a document nobody can see a
            // tab for, when no window event reaches the tracker to say so - the mirror of
            // the empty view that outlived its panes (2026-08-06). The object model is the
            // authority both ways: an empty open list with a module still shown IS the
            // empty workspace, and every close route passes through this publish. A standing
            // designer tab keeps the workspace: it is a tab, just not the host's.
            if (
                modules.Count == 0
                && _designerTabs.Count == 0
                && _historyTabs.Count == 0
                && _pqTabs.Count == 0
                && hadDocuments
            )
            {
                Log.Info("editor surface: the last module closed, showing the empty workspace");
                _watchingEmpty = true;
                surface.Clear();
                UpdatePolling();
            }

            // Dirty is a WORKBOOK fact - the editor persists all of a workbook's modules
            // together (probed 2026-08-04: a module edit flips Workbook.Saved false, Save
            // flips it true) - so it is read once per workbook and worn by every tab the
            // workbook owns.
            //
            // But the host's flag alone over-reports: it never flips back when an edit is
            // undone to the saved text, because the host does not diff. The dot should
            // (developer, 2026-08-04), so module text is snapshotted whenever the workbook is
            // known clean, and while the host says dirty the dot shows only if some module's
            // known text actually differs from its snapshot. A module with no snapshot to
            // compare keeps the flag's word.
            // WorkbookSaved crosses into the object model, so it is asked once per workbook even
            // though the answer is used once per module.
            var savedByProject = new Dictionary<string, bool?>(StringComparer.OrdinalIgnoreCase);

            // Any live document's text counts, not just the active one: a background tab's
            // typing is exactly as unsaved as the shown one's.
            string? CurrentTextOf(string module, string? display) =>
                surface.TextOf(module, display)
                    ?? (_writtenModules.TryGetValue(WrittenKey(module, display), out var written) ? written : null);

            // WHAT THE WORKBOOK HOLDS, which is what a clean workbook has saved. Always prefer the
            // committed native VBE baseline (or last written CodeModule text) over the surface's
            // Monaco buffer so neither in-flight typing nor a line-count-changing VBE rewrite where
            // AdoptLines aborted can poison _savedBaselines (#670).
            string? SavedTextOf(string module, string? display) =>
                surface.NativeBaselineOf(module, display)
                    ?? (_writtenModules.TryGetValue(WrittenKey(module, display), out var held) ? held : null)
                    ?? CurrentTextOf(module, display);

            // One module, one answer. The dot used to be a workbook fact worn by every tab the
            // workbook owned, on the grounds that saving persists all of a workbook's modules
            // together. That is true of SAVING and false of the question a tab strip is asked,
            // which is which of these have I changed (developer, 2026-08-06). A workbook-wide dot
            // marks four untouched tabs for one edit and tells nobody which one to look at.
            bool DirtyOf(string module, string? project)
            {
                var display = DisplayFromProjectId(project);

                if (display is not { Length: > 0 })
                {
                    return false;
                }

                if (!savedByProject.TryGetValue(display, out var saved))
                {
                    saved = WorkbookSaved(display);
                    savedByProject[display] = saved;
                    _lastPublishedSavedByDisplay[display] = saved;
                }

                var docKey = BaselineKey(display, module);

                // Unreadable must not invent a dot, and a saved workbook has nothing unsaved in it
                // unless this tab holds unwritten/break-deferred edits that have not reached
                // CodeModule yet (#607). A clean moment is also when the saved baseline is taken.
                if (saved != false)
                {
                    var dirtyWhenSaved = false;

                    if (saved == true)
                    {
                        if (SavedTextOf(module, display) is { } clean)
                        {
                            _savedBaselines[docKey] = clean;

                            // When the workbook is saved with zero unwritten edits, reconcile any
                            // remaining drift between Monaco and the committed VBE text (such as a
                            // line-count-changing VBE rewrite where AdoptLines aborted) so the next
                            // external workbook edit never triggers a false unsaved dot (#670).
                            if (
                                !surface.HasUnwritten(module, display)
                                && surface.TextOf(module, display) is { } surfaceText
                                && !string.Equals(surfaceText, clean, StringComparison.Ordinal)
                            )
                            {
                                surface.Sync(module, display, clean);
                            }
                        }

                        if (
                            surface.HasUnwritten(module, display)
                            && CurrentTextOf(module, display) is { } pendingText
                            && _savedBaselines.TryGetValue(docKey, out var cleanBaseline)
                        )
                        {
                            dirtyWhenSaved = !string.Equals(pendingText, cleanBaseline, StringComparison.Ordinal);
                        }
                    }

                    _lastPublishedDirtyByDoc[docKey] = dirtyWhenSaved;
                    return dirtyWhenSaved;
                }

                var text = CurrentTextOf(module, display);

                if (text is null)
                {
                    // Something in this workbook is unsaved, but nothing here says it was this
                    // module, and a dot on a tab whose text was never read is a guess.
                    _lastPublishedDirtyByDoc[docKey] = false;
                    return false;
                }

                if (!_savedBaselines.TryGetValue(docKey, out var baseline))
                {
                    // First sight of this module, with the workbook already dirty. Taking that as
                    // proof THIS module made it dirty put a dot on a tab nobody had typed in, the
                    // moment it was opened -- and on a workbook that has never been saved,
                    // permanently, because the clean moment that writes baselines never comes
                    // (developer, 2026-08-06: a fresh tab showing the unsaved dot immediately).
                    //
                    // The text as first read becomes the baseline instead, which is also what
                    // Don't Save restores, so the dot and the revert agree about what unchanged
                    // means.
                    _savedBaselines[docKey] = text;
                    _lastPublishedDirtyByDoc[docKey] = false;
                    return false;
                }

                var isDirty = !string.Equals(text, baseline, StringComparison.Ordinal);
                _lastPublishedDirtyByDoc[docKey] = isDirty;
                return isDirty;
            }

            // Designer tabs append after the mirrored panes, wearing their face. Their dirty
            // is always false HERE: unapplied markup is the page's own state, and the page
            // wears that dot itself rather than asking the host to relay it.
            var designerRows = _designerTabs
                .Select(tab => (tab.Module, Project: DisplayFromProjectId(tab.ProjectId)))
                .ToList();

            // Past-version tabs follow the designer rows, wearing the commit they show as their
            // face. Read-only, so never dirty: nothing typed into one reaches a module.
            var historyRows = _historyTabs
                .Select(
                    tab => (tab.Module, Project: DisplayFromProjectId(tab.ProjectId), Face: HistoryFaceOf(tab.Short))
                )
                .ToList();

            var pqRows = _pqTabs
                .Select(tab => (Module: tab.QueryName, Project: DisplayFromProjectId(tab.ProjectId)))
                .ToList();

            string[] names =
            [
                .. modules.Select(m => m.Name),
                .. designerRows.Select(d => d.Module),
                .. historyRows.Select(h => h.Module),
                .. pqRows.Select(p => p.Module)
            ];
            string?[] projects =
            [
                .. modules.Select(m => m.Project),
                .. designerRows.Select(d => d.Project),
                .. historyRows.Select(h => h.Project),
                .. pqRows.Select(p => p.Project)
            ];
            bool[] dirty =
            [
                .. modules.Select(m => DirtyOf(m.Name, m.Project)),
                .. designerRows.Select(_ => false),
                .. historyRows.Select(_ => false),
                .. pqRows.Select(_ => false)
            ];

            // Evict stale pre-save baselines for closed tabs of any workbook that just read as
            // saved (including workbooks with zero open code tabs such as History-only saves) so
            // reopening a previously saved-and-closed module after a later workbook edit never
            // shows a false dirty dot or reverts to pre-save code on Don't Save (#670).
            PruneClosedBaselinesForCleanWorkbooks(savedByProject, [.. modules.Select(m => (m.Name, m.Project))]);

            string?[]? faces = designerRows.Count == 0 && historyRows.Count == 0 && pqRows.Count == 0
                ? null
                :
                [
                    .. modules.Select(_ => (string?)null),
                    .. designerRows.Select(_ => (string?)"design"),
                    .. historyRows.Select(h => (string?)h.Face),
                    .. pqRows.Select(_ => (string?)PowerQueryFace)
                ];

            string? active;
            string? activeProject;
            string? activeFace;

            if (_activeDesignerTab is { } designer)
            {
                active = designer.Module;
                activeProject = DisplayFromProjectId(designer.ProjectId);
                activeFace = "design";
            }

            else if (_activeHistoryTab is { } history)
            {
                active = history.Module;
                activeProject = DisplayFromProjectId(history.ProjectId);
                activeFace = HistoryFaceOf(history.Short);
            }

            else if (_activePqTab is { } pq)
            {
                active = pq.QueryName;
                activeProject = DisplayFromProjectId(pq.ProjectId);
                activeFace = PowerQueryFace;
            }

            else
            {
                active = surface.Module;
                activeProject = DisplayFromProjectId(_shownProject);
                activeFace = null;
            }

            // Sent on change only: the polls re-derive this several times a second during an
            // episode, and an identical strip is not news to the page or the log.
            var key = string.Join("\0", names)
                + "\n"
                + string.Join("\0", projects)
                + "\n"
                + string.Join("\0", dirty)
                + "\n"
                + active
                + "\n"
                + activeProject
                + "\n"
                + string.Join("\0", faces ?? [])
                + "\n"
                + activeFace;

            if (key == _lastModulesKey)
            {
                TryCompletePendingSaveAsClose();
                return;
            }

            _lastModulesKey = key;
            Log.Verbose(
                $"modules: publish [{string.Join(",", names)}] dirty [{string.Join(",", dirty)}]"
                    + (designerRows.Count == 0
                        ? string.Empty
                        : $" designer [{string.Join(",", designerRows.Select(d => d.Module))}]")
            );
            surface.ShowModules(names, projects, active, activeProject, dirty, faces, activeFace);
            TryCompletePendingSaveAsClose();
        }
    }

    /// <summary>What the strip was last sent, so unchanged republishes send nothing.</summary>
    private string? _lastModulesKey;

    /// <summary>The host application, kept between reads; a refusal drops it for a re-find.</summary>
    private DispatchObject? _hostApp;

    /// <summary>
    /// Each module's text as of the workbook's last known-clean moment, keyed by workbook and
    /// module. This is what lets an edit undone back to the saved text drop its dot: the host
    /// flag never un-dirties, but the text can be compared.
    /// </summary>
    private readonly Dictionary<string, string> _savedBaselines = new(StringComparer.Ordinal);

    private static string BaselineKey(string display, string module) => (display + "\0" + module).ToLowerInvariant();

    /// <summary>
    /// Captures a module's pre-edit baseline when no baseline is yet recorded for it so an edit
    /// made immediately after opening a module or workbook (before an idle <see cref="PublishModules"/>
    /// tick runs) never lets <see cref="DirtyOf"/> snapshot the edited text as the saved baseline (#670).
    /// </summary>
    private void SeedSavedBaselineIfAbsent(string? display, string component, string? text)
    {
        if (display is not { Length: > 0 } || string.IsNullOrEmpty(component) || text is null)
        {
            return;
        }

        _savedBaselines.TryAdd(BaselineKey(display, component), text);
    }

    /// <summary>
    /// Evicts stale <see cref="_savedBaselines"/> entries for closed modules of any workbook whose
    /// <c>Workbook.Saved</c> flag reads <c>true</c>, including workbooks with zero open code tabs.
    /// Does zero COM work when every tracked baseline belongs to an already-open tab (#670).
    /// </summary>
    private void PruneClosedBaselinesForCleanWorkbooks(
        Dictionary<string, bool?>? alreadyCheckedSaved = null,
        IReadOnlyCollection<(string Module, string? Project)>? openDocs = null
    )
    {
        if (_savedBaselines.Count == 0)
        {
            return;
        }

        HashSet<string>? openKeys = null;

        if (openDocs is { Count: > 0 })
        {
            openKeys = new HashSet<string>(StringComparer.Ordinal);

            foreach (var (mod, proj) in openDocs)
            {
                if (DisplayFromProjectId(proj) is { Length: > 0 } openDisplay)
                {
                    openKeys.Add(BaselineKey(openDisplay, mod));
                }
            }
        }

        HashSet<string>? candidateDisplays = null;

        foreach (var key in _savedBaselines.Keys)
        {
            if (openKeys is not null && openKeys.Contains(key))
            {
                continue;
            }

            var sep = key.IndexOf('\0', StringComparison.Ordinal);

            if (sep > 0)
            {
                candidateDisplays ??= new(StringComparer.OrdinalIgnoreCase);
                candidateDisplays.Add(key[..sep]);
            }
        }

        if (candidateDisplays is null)
        {
            return;
        }

        foreach (var lowerDisplay in candidateDisplays)
        {
            var display = _projectNames.Values.FirstOrDefault(
                v => string.Equals(v, lowerDisplay, StringComparison.OrdinalIgnoreCase)
            )
                ?? lowerDisplay;

            bool? saved;

            if (alreadyCheckedSaved is not null && alreadyCheckedSaved.TryGetValue(display, out var known))
            {
                saved = known;
            }

            else
            {
                saved = WorkbookSaved(display);

                if (alreadyCheckedSaved is not null)
                {
                    alreadyCheckedSaved[display] = saved;
                }
            }

            if (saved != true)
            {
                continue;
            }

            HashSet<string>? keepOpen = null;

            if (openDocs is { Count: > 0 })
            {
                foreach (var (mod, proj) in openDocs)
                {
                    if (string.Equals(DisplayFromProjectId(proj), display, StringComparison.OrdinalIgnoreCase))
                    {
                        keepOpen ??= new(StringComparer.OrdinalIgnoreCase);
                        keepOpen.Add(mod);
                    }
                }
            }

            PruneClosedBaselinesForDisplay(display, keepOpen);
        }
    }

    /// <summary>
    /// Removes remembered <see cref="_savedBaselines"/> entries for closed modules of
    /// <paramref name="display"/> once the workbook has saved cleanly so closed tabs cannot
    /// retain stale pre-save snapshots (#670).
    /// </summary>
    private void PruneClosedBaselinesForDisplay(string display, HashSet<string>? keepOpenModules = null)
    {
        if (string.IsNullOrEmpty(display) || _savedBaselines.Count == 0)
        {
            return;
        }

        var prefix = display.ToLowerInvariant() + "\0";

        foreach (var key in _savedBaselines.Keys.ToArray())
        {
            if (!key.StartsWith(prefix, StringComparison.Ordinal))
            {
                continue;
            }

            var moduleName = key[prefix.Length..];

            if (keepOpenModules is not null && keepOpenModules.Contains(moduleName))
            {
                continue;
            }

            _savedBaselines.Remove(key);
            _lastPublishedDirtyByDoc.Remove(key);
        }
    }

    /// <summary>
    /// The host's collection of open documents, by the name the host gives it: Excel's Workbooks
    /// and Word's Documents answer the same members - Name, Saved, Save. Access has none: a
    /// database is not a document, its modules are saved into it by the editor's own Save, and
    /// the project's own flag says whether they need to be (see <see cref="WorkbookSaved"/>).
    /// Asking Access for Workbooks threw, the flag read as unknown, and a checkout over an
    /// unsaved edit went through where Excel would have refused it (2026-09-09).
    /// </summary>
    private static string? HostDocumentsProperty => Engine.HostApp.Name switch
    {
        "excel" => "Workbooks",
        "word" => "Documents",
        _ => null
    };

    /// <summary>
    /// The application's workbook wearing this display name, through the trust-free route, or
    /// null when the application or the name cannot be found. One walk, shared by the Saved
    /// read and the save itself: the two were the same Workbooks/Count/GetItem/match-on-Name
    /// loop written twice, differing only in what they did on the match (the audit's B23).
    /// Ownership transfers - the caller disposes; exceptions propagate to the callers, whose
    /// recoveries differ on purpose.
    /// </summary>
    private DispatchObject? FindWorkbookByDisplay(string display)
    {
        if (HostDocumentsProperty is not { } documents)
        {
            return null;
        }

        _hostApp ??= HostApplication.Find();

        if (_hostApp is null)
        {
            return null;
        }

        var found = FindInHostCollection(_hostApp, documents, display);

        if (found is null && Engine.HostApp.Name == "word")
        {
            found = FindInHostCollection(_hostApp, "Templates", display);
        }

        return found;
    }

    private static DispatchObject? FindInHostCollection(
        DispatchObject hostApp,
        string collectionProperty,
        string display
    )
    {
        using var items = hostApp.GetObject(collectionProperty);

        if (items is null)
        {
            return null;
        }

        if (
            Engine.HostApp.Name == "excel"
            && string.Equals(collectionProperty, "Workbooks", StringComparison.OrdinalIgnoreCase)
        )
        {
            items.WithItemBrokenDispatchFallback(Core.Editor.ExcelDispatchIds.TryResolveWorkbookFallback);
        }

        try
        {
            var direct = items.CallObject("Item", display);

            if (direct is not null)
            {
                var transferred = false;

                try
                {
                    if (string.Equals(direct.GetString("Name"), display, StringComparison.OrdinalIgnoreCase))
                    {
                        transferred = true;
                        return direct;
                    }
                }

                finally
                {
                    if (!transferred)
                    {
                        direct.Dispose();
                    }
                }
            }
        }

        catch (Exception)
        {
            // Collection does not index by this display spelling or refused direct lookup; scan instead.
        }

        return items.FirstItemMatching(
            item => string.Equals(item.GetString("Name"), display, StringComparison.OrdinalIgnoreCase)
        );
    }

    /// <summary>AutoSave answers per document display name, with when each was read.</summary>
    private readonly Dictionary<string, (bool On, long At)> _autoSaveRead = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Whether a document has AutoSave on, read through the trust-free application route and
    /// held for five seconds: this is asked on keystrokes, and the switch is flipped by hand.
    /// False when it cannot be read - an Office older than the property, Access, a document
    /// never saved - which keeps the ordinary write-back (#94).
    /// </summary>
    private bool DocumentAutoSaveOn(string? display)
    {
        if (display is null)
        {
            return false;
        }

        var now = Environment.TickCount64;

        if (_autoSaveRead.TryGetValue(display, out var held) && now - held.At < 5000)
        {
            return held.On;
        }

        var on = false;

        try
        {
            using var book = FindWorkbookByDisplay(display);
            on = book?.GetBool("AutoSaveOn") ?? false;
#if DEBUG
            // AutoSave needs a document in OneDrive or SharePoint, which no fixture is, so dev
            // builds can claim it for every document to drive the held write-back by hand.
            on |= Environment.GetEnvironmentVariable("XLIDE_DEV_AUTOSAVE") == "1";
#endif
        }

        catch (Exception)
        {
            // No such property on this host or this Office; the ordinary write-back stands.
        }

        if (!held.Equals(default((bool, long))) && held.On != on)
        {
            Log.Info($"autosave: {display} is now {(on ? "on - typing is written as each line is left" : "off")}");
        }

        else if (held.Equals(default((bool, long))) && on)
        {
            Log.Info($"autosave: {display} has AutoSave on - typing is written as each line is left");
        }

        _autoSaveRead[display] = (on, now);
        return on;
    }

    private readonly WorkbookSavedCache _workbookSavedCache = new();

    private void NoteWorkbookSaveRequested() => _workbookSavedCache.NoteSaveRequested(Environment.TickCount64);

    private void InvalidateWorkbookSavedCache(string? display = null) => _workbookSavedCache.Invalidate(display);

    private void ForgetWorkbookSavedCache(HashSet<string> liveDisplays)
    {
        _workbookSavedCache.ForgetOutside(liveDisplays);

        foreach (var stale in _lastPublishedSavedByDisplay.Keys
            .Where(d => !liveDisplays.Contains(d))
            .ToArray())
        {
            _lastPublishedSavedByDisplay.Remove(stale);
        }

        foreach (var staleKey in _lastPublishedDirtyByDoc.Keys.ToArray())
        {
            var sep = staleKey.IndexOf('\0', StringComparison.Ordinal);

            if (sep <= 0 || !liveDisplays.Contains(staleKey[..sep]))
            {
                _lastPublishedDirtyByDoc.Remove(staleKey);
            }
        }
    }

    /// <summary>
    /// Checks cached/throttled <c>Workbook.Saved</c> state and open-document unwritten dirty
    /// transitions during the 1000ms idle poll tier, calling <see cref="PublishModules"/> only
    /// when saved or per-document dirty state actually flipped (#658, #670).
    /// </summary>
    private void WatchSavedStateOnIdle()
    {
        TryCompletePendingSaveAsClose();

        if (_editorSurface is not { OpenDocuments.Count: > 0 } surface)
        {
            PruneClosedBaselinesForCleanWorkbooks(alreadyCheckedSaved: null, openDocs: null);
            return;
        }

        Dictionary<string, bool?>? checkedSaved = null;

        foreach (var (module, project) in surface.OpenDocuments)
        {
            if (string.IsNullOrEmpty(project))
            {
                continue;
            }

            checkedSaved ??= new(StringComparer.OrdinalIgnoreCase);

            if (!checkedSaved.TryGetValue(project, out var currentSaved))
            {
                currentSaved = WorkbookSaved(project);
                checkedSaved[project] = currentSaved;

                if (!_lastPublishedSavedByDisplay.TryGetValue(project, out var lastSaved) || currentSaved != lastSaved)
                {
                    PublishModules();
                    return;
                }
            }

            var docKey = BaselineKey(project, module);
            var hasUnwritten = surface.HasUnwritten(module, project);
            var dirtyNow = currentSaved switch
            {
                true when hasUnwritten => surface.TextOf(module, project) is { } pending
                    && _savedBaselines.TryGetValue(docKey, out var cleanBase)
                    && !string.Equals(pending, cleanBase, StringComparison.Ordinal),
                false => surface.TextOf(module, project) is { } text
                    && _savedBaselines.TryGetValue(docKey, out var dirtyBase)
                    && !string.Equals(text, dirtyBase, StringComparison.Ordinal),
                _ => false
            };

            if (_lastPublishedDirtyByDoc.TryGetValue(docKey, out var lastDirty) && lastDirty != dirtyNow)
            {
                PublishModules();
                return;
            }
        }

        PruneClosedBaselinesForCleanWorkbooks(checkedSaved, surface.OpenDocuments);
    }

    /// <summary>
    /// Migrates all session-owned state, tabs, baselines, breakpoints, and open Monaco models in
    /// place when a live <c>VBProject</c> changes identity/display name (such as <c>Book1</c> -&gt;
    /// <c>Saved.xlsm</c> on <c>Save As</c>) (#658).
    /// </summary>
    private void AdoptProjectRename(string oldId, string oldDisplay, string newId, string newDisplay)
    {
        Log.Info($"project: '{oldDisplay}' ({oldId}) saved as '{newDisplay}' ({newId}); migrating state");

        _projectNames[newId] = newDisplay;

        if (!string.Equals(oldId, newId, StringComparison.OrdinalIgnoreCase))
        {
            if (_projectVbaNames.TryRemove(oldId, out var vbaName))
            {
                _projectVbaNames[newId] = vbaName;
            }

            if (string.Equals(_shownProject, oldId, StringComparison.OrdinalIgnoreCase))
            {
                _shownProject = newId;
            }

            if (string.Equals(_lastNativeActive.Project, oldId, StringComparison.OrdinalIgnoreCase))
            {
                _lastNativeActive = (_lastNativeActive.Module, newId);
            }

            if (string.Equals(_propertiesProject, oldId, StringComparison.OrdinalIgnoreCase))
            {
                _propertiesProject = newId;
            }

            if (_changeLogs.Remove(oldId, out var log))
            {
                _changeLogs[newId] = log;
            }

            for (var i = 0; i < _designerTabs.Count; i++)
            {
                if (string.Equals(_designerTabs[i].ProjectId, oldId, StringComparison.OrdinalIgnoreCase))
                {
                    var mod = _designerTabs[i].Module;
                    _designerTabs[i] = (mod, newId);

                    if (_designerFingerprints.Remove(DesignerFingerprintKey(oldId, mod), out var fp))
                    {
                        _designerFingerprints[DesignerFingerprintKey(newId, mod)] = fp;
                    }
                }
            }

            if (
                _activeDesignerTab is { } activeDes
                && string.Equals(activeDes.ProjectId, oldId, StringComparison.OrdinalIgnoreCase)
            )
            {
                _activeDesignerTab = (activeDes.Module, newId);
            }

            for (var i = 0; i < _historyTabs.Count; i++)
            {
                if (string.Equals(_historyTabs[i].ProjectId, oldId, StringComparison.OrdinalIgnoreCase))
                {
                    _historyTabs[i] = _historyTabs[i] with { ProjectId = newId };
                }
            }

            if (
                _activeHistoryTab is { } activeHist
                && string.Equals(activeHist.ProjectId, oldId, StringComparison.OrdinalIgnoreCase)
            )
            {
                _activeHistoryTab = activeHist with { ProjectId = newId };
            }

            for (var i = 0; i < _pqTabs.Count; i++)
            {
                if (string.Equals(_pqTabs[i].ProjectId, oldId, StringComparison.OrdinalIgnoreCase))
                {
                    _pqTabs[i] = _pqTabs[i] with { ProjectId = newId };
                }
            }

            if (
                _activePqTab is { } activePq
                && string.Equals(activePq.ProjectId, oldId, StringComparison.OrdinalIgnoreCase)
            )
            {
                _activePqTab = activePq with { ProjectId = newId };
            }

            if (_pendingBreakpointRestores.Count > 0)
            {
                var rekeyed = _pendingBreakpointRestores
                    .Select(
                        e => string.Equals(e.ProjectId, oldId, StringComparison.OrdinalIgnoreCase)
                            ? (e.Component, (string?)newId, e.Line)
                            : e
                    )
                    .ToList();
                _pendingBreakpointRestores.Clear();

                foreach (var entry in rekeyed)
                {
                    _pendingBreakpointRestores.Enqueue(entry);
                }
            }

            for (var i = 0; i < _deferredBreakpointRestores.Count; i++)
            {
                if (string.Equals(_deferredBreakpointRestores[i].ProjectId, oldId, StringComparison.OrdinalIgnoreCase))
                {
                    var e = _deferredBreakpointRestores[i];
                    _deferredBreakpointRestores[i] = (e.Component, newId, e.Line);
                }
            }

            if (_pendingUserBreakpointToggles.Count > 0)
            {
                var rekeyedToggles = _pendingUserBreakpointToggles
                    .Select(
                        e => string.Equals(e.ProjectId, oldId, StringComparison.OrdinalIgnoreCase)
                            ? (e.Component, (string?)newId, e.Line)
                            : e
                    )
                    .ToList();
                _pendingUserBreakpointToggles.Clear();

                foreach (var entry in rekeyedToggles)
                {
                    _pendingUserBreakpointToggles.Enqueue(entry);
                }
            }

            if (
                _returnAfterDeferredRestore is { } ret
                && string.Equals(ret.ProjectId, oldId, StringComparison.OrdinalIgnoreCase)
            )
            {
                _returnAfterDeferredRestore = (ret.Component, newId, ret.Line, ret.Column);
            }

            AdoptTestProjectRename(oldId, newId, newDisplay);
            AdoptFolderProjectRename(oldId, newId);
            AdoptTagsProjectRename(oldId, newId, newDisplay);
            AdoptAttributeProjectRename(oldId, newId);
        }

        static void RekeyDisplayPrefix<TValue>(
            Dictionary<string, TValue> map,
            string fromDisplay,
            string toDisplay,
            Func<TValue, TValue>? transform = null
        )
        {
            if (string.Equals(fromDisplay, toDisplay, StringComparison.Ordinal))
            {
                return;
            }

            var prefix = fromDisplay + "\0";

            foreach (var (k, val) in map.ToArray())
            {
                if (k.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    map.Remove(k);
                    var nextKey = toDisplay.ToLowerInvariant() + k[fromDisplay.Length..];
                    map[nextKey] = transform is not null ? transform(val) : val;
                }
            }
        }

        if (!string.Equals(oldDisplay, newDisplay, StringComparison.Ordinal))
        {
            RekeyDisplayPrefix(_savedBaselines, oldDisplay, newDisplay);
            RekeyDisplayPrefix(_lastPublishedDirtyByDoc, oldDisplay, newDisplay);
            RekeyDisplayPrefix(_writtenModules, oldDisplay, newDisplay);
            RekeyDisplayPrefix(_breakpoints, oldDisplay, newDisplay, rec => rec with { Project = newDisplay });
            RekeyDisplayPrefix(_saidAboutWrite, oldDisplay, newDisplay);
            RekeyDisplayPrefix(_saidAboutConversion, oldDisplay, newDisplay);

            if (_autoSaveRead.Remove(oldDisplay, out var autoSave))
            {
                _autoSaveRead[newDisplay] = autoSave;
            }

            InvalidateWorkbookSavedCache(oldDisplay);
            InvalidateWorkbookSavedCache(newDisplay);
            _lastPublishedSavedByDisplay.Remove(oldDisplay);
            _editorSurface?.AdoptProjectRename(oldDisplay, newDisplay);
        }

        AdoptPendingSaveAsCloseRename(oldId, oldDisplay, newId, newDisplay);

        foreach (var pubKey in _designerMarkupPublished.ToArray())
        {
            var sep = pubKey.IndexOf('\0', StringComparison.Ordinal);

            if (sep <= 0)
            {
                continue;
            }

            var head = pubKey[..sep];

            if (string.Equals(head, oldId, StringComparison.OrdinalIgnoreCase))
            {
                _designerMarkupPublished.Remove(pubKey);
                _designerMarkupPublished.Add(newId + pubKey[sep..]);
            }

            else if (string.Equals(head, oldDisplay, StringComparison.OrdinalIgnoreCase))
            {
                _designerMarkupPublished.Remove(pubKey);
                _designerMarkupPublished.Add(newDisplay + pubKey[sep..]);
            }
        }

        foreach (var (defKey, entry) in _deferredDesignerMarkup.ToArray())
        {
            var sep = defKey.IndexOf('\0', StringComparison.Ordinal);

            if (sep > 0 && string.Equals(defKey[..sep], oldDisplay, StringComparison.OrdinalIgnoreCase))
            {
                _deferredDesignerMarkup.Remove(defKey);
                _deferredDesignerMarkup[newDisplay + defKey[sep..]] = (entry.Module, newDisplay);
            }
        }
    }

    /// <summary>
    /// A workbook's Saved flag, by display name, through the same trust-free application route
    /// the evaluator uses. Null when it cannot be read - a missing dot is a small wrong, a
    /// lying dot is a large one, so unknown must never invent one.
    /// </summary>
    private bool? WorkbookSaved(string display)
    {
        var now = Environment.TickCount64;

        if (_workbookSavedCache.TryGet(display, now, out var cached))
        {
            return cached;
        }

        try
        {
            bool? saved = null;
            using var book = FindWorkbookByDisplay(display);

            if (book is not null)
            {
                saved = book.GetBool("Saved");
            }

            else if (HostDocumentsProperty is null)
            {
                // A host with no document to ask - Access - is asked about the PROJECT instead: the
                // editor's own flag for whether its modules have been saved since they changed,
                // which is the question every caller here is asking anyway.
                using var project = FindProjectByDisplayName(display);
                saved = project?.GetBool("Saved");
            }

            _workbookSavedCache.Store(display, saved, now);
            return saved;
        }

        catch (Exception)
        {
            // The application answer went stale - a workbook closed mid-read, or the host is
            // busy. Re-found on the next read.
            InvalidateWorkbookSavedCache(display);
            _hostApp?.Dispose();
            _hostApp = null;
        }

        return null;
    }

    /// <summary>
    /// A module's text reduced to something two sides can be compared on.
    ///
    /// Line endings are normalised and trailing blank lines dropped, because the host and the
    /// page genuinely disagree about both and neither disagreement is a defect: VBA stores CRLF
    /// and counts a trailing line the page does not draw. Everything else must match exactly -
    /// a single changed character is a real difference and has to register as one.
    ///
    /// Null for no text at all, which is a different answer from empty text and is reported as
    /// such: a module the surface does not hold is not a module it holds wrongly.
    /// </summary>
    private static string? ContentKey(string? text)
    {
        if (text is null)
        {
            return null;
        }

        var normalised = text
            .Replace("\r\n", "\n")
            .Replace('\r', '\n')
            .TrimEnd('\n');
        return $"{normalised.Length}:{normalised.GetHashCode(StringComparison.Ordinal)}";
    }

    /// <summary>
    /// What the developer calls a project, from its identity alone: the file's name for a saved
    /// workbook, the identity itself otherwise. Lowercase for saved ones - comparisons on the
    /// page side are case-insensitive.
    /// </summary>
    private string? DisplayFromProjectId(string? projectId)
    {
        if (string.IsNullOrEmpty(projectId))
        {
            return null;
        }

        // The name the tree was built with, when there is one. An unsaved workbook's id carries
        // its COM identity ("vbaproject#24ce5821b58") because its name is not unique, and that
        // is an id to key by, never a thing to show a developer.
        if (_projectNames.TryGetValue(projectId, out var shown) && shown.Length > 0)
        {
            return shown;
        }

        // Callers such as DirtyOf pass an already-resolved display name (which may legitimately
        // contain '#' like "Report #1.xlsm"); never treat a known display name as a synthetic id (#670).
        foreach (var existingDisplay in _projectNames.Values)
        {
            if (string.Equals(existingDisplay, projectId, StringComparison.OrdinalIgnoreCase))
            {
                return existingDisplay;
            }
        }

        return Core.Editor.ProjectDisplayName.FromIdentity(projectId);
    }

    /// <summary>
    /// The modules with open panes, or null when the pane collection refuses entirely.
    ///
    /// From the collection, per item and tolerantly, and never from the tracker's window map. The
    /// windows cannot carry this list: with maximised panes the editor keeps a window only for
    /// the ACTIVE pane and destroys the others, so the map holds one entry however many panes are
    /// open. What the collection cannot be trusted with is a member that has just died, so a dead
    /// member is skipped rather than taking the list with it.
    /// </summary>
    private List<(string Name, string? Project)>? ReadOpenModules() => ReadOpenModules(out _);

    private List<(string Name, string? Project)>? ReadOpenModules(out bool sawUnindexedProject)
    {
        sawUnindexedProject = false;

        try
        {
            using var panes = _editor.GetObject("CodePanes");
            var count = panes?.GetInt32("Count") ?? 0;

            // prettycsharp-ignore
            var modules = new List<(string Name, string? Project)>(count);

            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var pane = panes!.GetItem(i);
                    using var module = pane?.GetObject("CodeModule");
                    using var component = module?.GetObject("Parent");

                    if (component?.GetString("Name") is not { Length: > 0 } name || IsEphemeralComponent(name))
                    {
                        continue;
                    }

                    // The workbook the tab belongs to, by the name the tree uses, so the strip
                    // can say WHICH Module1 when two workbooks hold one.
                    string? owner = null;

                    try
                    {
                        using var collection = component.GetObject("Collection");
                        using var project = collection?.GetObject("Parent");

                        if (project is not null)
                        {
                            // THE SAME NAME THE TREE USES, which is not always the project's own.
                            //
                            // Two unsaved workbooks are both "VBAProject", so the tree numbers
                            // them; this labelled a tab's project with the raw name instead, and
                            // the two halves of the same window disagreed. The strip published
                            // `projects: ["VBAProject", ...]` beside `activeProject:
                            // "VBAProject 01"`, so activating a module in a numbered workbook
                            // matched no tab and quietly did nothing: clicking Sheet1 under
                            // VBAProject 01 left whatever was already open on screen, which
                            // reads as the click landing on the wrong workbook (2026-08-08).
                            var projectId = ProjectReader.Identity(project).Id;

                            if (!_projectNames.IsEmpty && !_projectNames.ContainsKey(projectId))
                            {
                                sawUnindexedProject = true;
                            }

                            owner = DisplayFromProjectId(projectId);
                        }
                    }

                    catch (Exception)
                    {
                        // A tab without a workbook is still a tab.
                    }

                    if (
                        !modules.Any(
                            m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(m.Project, owner, StringComparison.OrdinalIgnoreCase)
                        )
                    )
                    {
                        modules.Add((name, owner));
                    }
                }

                catch (Exception)
                {
                    // The pane that would not answer is the one that is going away.
                }
            }

            return modules;
        }

        catch (Exception ex)
        {
            Log.Info($"modules: the pane list would not answer ({ex.GetType().Name})");
            return null;
        }
    }

    /// <summary>
    /// A worksheet's or chart's name on its tab, for the explorer to show beside its code name
    /// (#98): "Sheet4 (Sheet1)" when the two have drifted apart, as the native Project Explorer
    /// shows it. Read through the component's Properties, the trust-free road the Properties
    /// panel already takes. Only a sheet has an Index, so the workbook's own module - whose Name
    /// is the file - and every other host's documents answer null.
    /// </summary>
    private static string? SheetCaptionOf(DispatchObject component, int type) =>
        type == DocumentComponent
            && HostApp.Name == "excel"
            && Xlide.Vbe.Shim.Editor.FormDesignService.PropertyInt(component, "Index") is not null
            ? Xlide.Vbe.Shim.Editor.FormDesignService.PropertyText(component, "Name")
            : null;

    /// <summary>The sheet captions the tree was last published with, to notice a renamed tab.</summary>
    private string? _publishedCaptions;

    /// <summary>The sorted unlocked readable project IDs last published, to invalidate cached type libraries.</summary>
    private string? _lastReadableProjectsKey;

    /// <summary>
    /// The developer came back to the editor: a tab renamed in Excel meanwhile shows in the tree
    /// now (#98). Nothing announces a rename, and the component watch sees only components
    /// arriving and leaving, so the captions are compared once per return rather than polled.
    /// </summary>
    private void OnSurfaceFocused()
    {
        NoteSurfaceFocusConfirmed();

        if (HostApp.Name != "excel" || _publishedCaptions is null)
        {
            return;
        }

        if (SheetCaptionSignature() is { } now && now != _publishedCaptions)
        {
            Log.Info("explorer: a sheet's tab name changed; the tree follows");
            PublishProjects();
        }
    }

    /// <summary>Every unlocked project's sheet captions, in order, as one string; null when unreadable.</summary>
    private string? SheetCaptionSignature()
    {
        try
        {
            var signature = new System.Text.StringBuilder();
            using var projects = _editor.GetObject("VBProjects");
            var count = projects?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var project = projects!.GetItem(i);

                if (project is null || ProjectReader.IsLocked(project))
                {
                    continue;
                }

                signature.Append('|');
                ForEachRealComponent(project, (component, name) =>
                {
                    if (SheetCaptionOf(component, component.GetInt32("Type")) is { } caption)
                    {
                        signature
                            .Append(name)
                            .Append('=')
                            .Append(caption)
                            .Append(';');
                    }
                });
            }

            return signature.ToString();
        }

        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// Sends the surface the whole project tree, for its explorer.
    ///
    /// Every component, not only the ones with a pane open: this is what the developer navigates
    /// by, so it has to show modules that have never been opened. Reading a component's pane would
    /// create one, so nothing here touches CodeModule.
    /// </summary>
    private string[]? _startupDirectories;
    private long _startupDirectoriesRefreshedAtMs;
    private const long StartupDirectoriesRefreshIntervalMs = 30_000;

    private string[] StartupDirectories()
    {
        var now = Environment.TickCount64;

        if (
            _startupDirectories is not null
                && now - _startupDirectoriesRefreshedAtMs < StartupDirectoriesRefreshIntervalMs
        )
        {
            return _startupDirectories;
        }

        var dirs = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void AddDir(string? path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                return;
            }

            var trimmed = path.Trim();

            if (seen.Add(trimmed))
            {
                dirs.Add(trimmed);
            }
        }

        var appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);

        if (!string.IsNullOrWhiteSpace(appData))
        {
            if (string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
            {
                AddDir(Path.Combine(appData, "Microsoft", "Excel", "XLSTART"));
            }

            else if (string.Equals(HostApp.Name, "word", StringComparison.OrdinalIgnoreCase))
            {
                AddDir(Path.Combine(appData, "Microsoft", "Word", "STARTUP"));
            }
        }

        if (Path.GetDirectoryName(Environment.ProcessPath) is { Length: > 0 } processDir)
        {
            if (string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
            {
                AddDir(Path.Combine(processDir, "XLSTART"));
            }

            else if (string.Equals(HostApp.Name, "word", StringComparison.OrdinalIgnoreCase))
            {
                AddDir(Path.Combine(processDir, "STARTUP"));
            }
        }

        var queriedHost = HostApp.Name is not ("excel" or "word" or "visio");

        if (!queriedHost)
        {
            try
            {
                using var host = HostApplication.Find(quiet: true);

                if (host is not null)
                {
                    queriedHost = true;

                    if (string.Equals(HostApp.Name, "visio", StringComparison.OrdinalIgnoreCase))
                    {
                        var raw = host.GetString("StartupPaths");

                        if (!string.IsNullOrWhiteSpace(raw))
                        {
                            foreach (var segment in raw.Split(';', StringSplitOptions.RemoveEmptyEntries))
                            {
                                AddDir(segment);
                            }
                        }
                    }

                    else
                    {
                        AddDir(host.GetString("StartupPath"));

                        if (string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
                        {
                            AddDir(host.GetString("AltStartupPath"));
                        }
                    }
                }
            }

            catch
            {
                // Keep static fallback directories and retry on the next refresh instead of freezing a 30s TTL.
            }
        }

        var resolved = dirs.ToArray();

        if (queriedHost)
        {
            _startupDirectories = resolved;
            _startupDirectoriesRefreshedAtMs = now;
        }

        return resolved;
    }

    private void PublishProjects()
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return;
        }

        using var activityScope = HostActivity.Enter("publishProjects");

        try
        {
            using var projects = _editor.GetObject("VBProjects");
            var projectCount = projects?.GetInt32("Count") ?? 0;

            /*
             * TWO UNSAVED WORKBOOKS ARE BOTH CALLED "VBAProject", AND THE TREE SHOWED BOTH.
             *
             * A workbook that has never been saved has no file name, and for a while the only
             * name the tree could call it was the project's own - "VBAProject" for every new
             * workbook, two of them two identical rows (reported 2026-08-08). The display walks
             * the same axis as saved workbooks now: the host's own name, "Book1", unique by the
             * host's construction (#14). The numbering below stays as the backstop for any name
             * collision that still arises - a host that answers no document name falls back to
             * the project name, and two of THOSE side by side still need telling apart.
             *
             * A name shared by more than one project is numbered: "VBAProject 01",
             * "VBAProject 02", in the order the editor lists them. A name that is unique is left
             * exactly as it is, because "Book1.xlsm 01" would be noise.
             *
             * Counted first, over the whole set, because numbering needs to know whether there is
             * anything to disambiguate FROM. The names are then reused below rather than read
             * again, so the tree, the title bar and every id-to-name lookup agree on one spelling.
             */
            var displays = new List<string?>(projectCount);
            var tearingDown = new bool[projectCount];

            for (var i = 1; i <= projectCount; i++)
            {
                using var project = projects!.GetItem(i);

                if (project is null)
                {
                    displays.Add(null);
                    continue;
                }

                var comId = ProjectReader.ComIdentityOf(project);
                var savedPath = ProjectReader.SavedPathOf(project);

                if (IsTearingDownClosedProject(project, comId, savedPath))
                {
                    tearingDown[i - 1] = true;
                    displays.Add(null);
                    continue;
                }

                displays.Add(WorkbookDisplayName(project));
            }

            var shared = displays
                .Where(name => name is not null)
                .Select(name => name!)
                .GroupBy(name => name, StringComparer.OrdinalIgnoreCase)
                .Where(group => group.Count() > 1)
                .Select(group => group.Key)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);

            var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var numbered = new List<string>(displays.Count);

            foreach (var name in displays)
            {
                if (name is null)
                {
                    numbered.Add("VBAProject");
                    continue;
                }

                if (!shared.Contains(name))
                {
                    numbered.Add(name);
                    continue;
                }

                seen[name] = seen.TryGetValue(name, out var count) ? count + 1 : 1;
                numbered.Add($"{name} {seen[name]:00}");
            }

            var tree = new List<SurfaceProject>(projectCount);
            var captions = new System.Text.StringBuilder();
            var shape = new System.Text.StringBuilder().Append(projectCount);
            var shapeValid = true;
            var live = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var readable = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var locked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var liveComIds = new HashSet<nint>();
            var sawProjectRename = false;

            for (var i = 1; i <= projectCount; i++)
            {
                using var project = projects!.GetItem(i);

                if (project is null)
                {
                    shape.Append("|-");
                    continue;
                }

                var comId = ProjectReader.ComIdentityOf(project);
                var savedPath = ProjectReader.SavedPathOf(project);

                if (tearingDown[i - 1] || IsTearingDownClosedProject(project, comId, savedPath))
                {
                    if (comId != 0)
                    {
                        liveComIds.Add(comId);

                        if (_projectComIdentities.TryGetValue(comId, out var prevTear))
                        {
                            _projectComIdentities[comId] = (
                                prevTear.ProjectId,
                                prevTear.Display,
                                prevTear.HadSavedPath,
                                TearingDown: true
                            );
                        }
                    }

                    shapeValid = false;
                    shape.Append("|-");
                    continue;
                }

                var identity = ProjectReader.Identity(project).Id;
                var display = numbered[i - 1];

                if (comId != 0)
                {
                    liveComIds.Add(comId);

                    if (
                        _projectComIdentities.TryGetValue(comId, out var prevIdentity)
                        && !prevIdentity.TearingDown
                        && _projectNames.ContainsKey(prevIdentity.ProjectId)
                        && (savedPath is { Length: > 0 }
                            || string.Equals(prevIdentity.ProjectId, identity, StringComparison.OrdinalIgnoreCase))
                        && (!string.Equals(prevIdentity.ProjectId, identity, StringComparison.OrdinalIgnoreCase)
                            || !string.Equals(prevIdentity.Display, display, StringComparison.Ordinal))
                    )
                    {
                        AdoptProjectRename(prevIdentity.ProjectId, prevIdentity.Display, identity, display);
                        sawProjectRename = true;
                    }

                    _projectComIdentities[comId] = (
                        identity,
                        display,
                        HadSavedPath: !string.IsNullOrEmpty(savedPath),
                        TearingDown: false
                    );
                }

                var projectName = project.GetString("Name");
                var ignored = IsProjectIgnored(identity, display, projectName);
                var startup = StartupProjectClassifier.IsStartupProject(
                    savedPath,
                    display,
                    HostApp.Name,
                    StartupDirectories()
                );
                _projectNames[identity] = display;

                if (!string.IsNullOrWhiteSpace(projectName))
                {
                    _projectVbaNames[identity] = projectName;
                }

                live.Add(identity);

                // The protected project's components cannot be read, but its name and Protection
                // can. Keep the project row so the developer can ask the native VBE to unlock it.
                // Still avoid VBComponents here: it raises on a locked project and one refusal used
                // to prevent the entire tree from being published.
                if (ProjectReader.IsLocked(project))
                {
                    locked.Add(identity);
                    shape
                        .Append('|')
                        .Append(identity)
                        .Append(":-");
                    tree.Add(new SurfaceProject(display, [], Locked: true, Ignored: ignored, Startup: startup));
                    continue;
                }

                if (shapeValid && project.GetInt32("Mode") == RunMode)
                {
                    shapeValid = false;
                }

                using var components = project.GetObject("VBComponents");

                if (components is null)
                {
                    shapeValid = false;
                    continue;
                }

                readable.Add(identity);

                // Walk VBComponents once for both the tree and ComponentShape so publishing does
                // not repeat two extra COM passes over every project.
                var componentCount = components.GetInt32("Count");
                var members = new List<SurfaceComponent>(componentCount);
                string? lastRawName = null;

                for (var j = 1; j <= componentCount; j++)
                {
                    try
                    {
                        using var component = components.GetItem(j);
                        var name = component?.GetString("Name");

                        if (j == componentCount)
                        {
                            lastRawName = name;
                        }

                        if (component is not null && name is { Length: > 0 } && !IsEphemeralComponent(name))
                        {
                            var type = component.GetInt32("Type");
                            members.Add(
                                new SurfaceComponent(
                                    name,
                                    type,
                                    FolderOf(identity, component, name),
                                    SheetCaptionOf(component, type)
                                )
                            );
                        }
                    }

                    catch (Exception ex)
                    {
                        if (j == componentCount)
                        {
                            shapeValid = false;
                        }

                        Log.Verbose($"components: entry {j} could not be read ({ex.GetType().Name})");
                    }
                }

                if (shapeValid)
                {
                    if (IsEphemeralComponent(lastRawName))
                    {
                        shapeValid = false;
                    }

                    else
                    {
                        shape
                            .Append('|')
                            .Append(identity)
                            .Append(':')
                            .Append(componentCount)
                            .Append(':')
                            .Append(lastRawName);
                    }
                }

                PruneFolders(identity, members.Select(member => member.Name));
                PruneTags(identity, members.Select(member => member.Name));

                // The same spelling SheetCaptionSignature builds, so a return to the editor
                // republishes only when a tab name has really changed.
                captions.Append('|');

                foreach (var member in members.Where(member => member.Caption is not null))
                {
                    captions
                        .Append(member.Name)
                        .Append('=')
                        .Append(member.Caption)
                        .Append(';');
                }

                // The cased name against the id, so the title bar can name the workbook on a tab
                // switch without a COM call. The id is a lowercased path and everything derived
                // from it reads "debugfixture.xlsm"; this is the spelling the shell uses.
                //
                // The NUMBERED name, from the pass above, so the tree and the title bar call a
                // workbook the same thing. A name only the tree knew would leave the title bar
                // saying "VBAProject" for both of two workbooks the tree had told apart.
                tree.Add(new SurfaceProject(display, [.. members], Ignored: ignored, Startup: startup));
            }

            surface.ShowProjects([.. tree]);
            _publishedCaptions = captions.ToString();

            if (_nativeExplorerUnlockProject is { } unlocking && !locked.Contains(unlocking))
            {
                CloseNativeExplorerAfterUnlock();
            }

            // What the tree now shows, for the watch to compare against. Every publish writes
            // it, whoever asked, so a change a gesture in here has already republished for is
            // never reacted to a second time a tick later (which would be a second analysis
            // pass for nothing). A shape the editor could not freeze leaves the last one standing.
            if (shapeValid)
            {
                _publishedShape = shape.ToString();
            }

            // A NAME IS FOR A PROJECT THAT EXISTS. This map never forgot, so a project the
            // editor holds for a beat while a closed workbook is torn down kept its entry for
            // the rest of the session - and anything that trusted "the tree knows this one"
            // went on trusting it, which is how a ghost file called VBAProject kept appearing
            // in the Tests pane after a close (measured 2026-08-20).
            foreach (var staleCom in _projectComIdentities.Keys
                .Where(id => !liveComIds.Contains(id))
                .ToList())
            {
                _projectComIdentities.Remove(staleCom);
            }

            var closedAnyProject = false;

            foreach (var stale in _projectNames.Keys
                .Where(id => !live.Contains(id))
                .ToList())
            {
                if (_projectNames.TryRemove(stale, out var closedDisplay))
                {
                    closedAnyProject = true;
                    PruneClosedProjectRuntimeState(stale, closedDisplay);
                }

                _projectVbaNames.TryRemove(stale, out _);
            }

            if (closedAnyProject)
            {
                EnsureActiveProjectIsLive();
            }

            var readableKey = string.Join("\0", readable.OrderBy(id => id, StringComparer.OrdinalIgnoreCase));

            if (!string.Equals(_lastReadableProjectsKey, readableKey, StringComparison.Ordinal))
            {
                _lastReadableProjectsKey = readableKey;
                InvalidateTypeLibraries();
            }

            // The tree is where a file opening or closing is noticed, so it is where the Tests
            // pane hears about either: its own picture is merged per analysis snapshot, and
            // neither event produces one.
            ReconcileTestFiles(readable);

            if (sawProjectRename)
            {
                PublishModules();
                PublishProperties();
                _analysis?.Reanalyse();
            }
        }

        catch (Exception ex)
        {
            Log.Error("explorer: the project tree could not be read", ex);
        }
    }

    /// <summary>
    /// Detects a <c>VBProject</c> that VBE7 retains in <c>VBProjects</c> for a message-pump beat
    /// right after its host workbook/document closes. During teardown, a previously saved project
    /// loses its <c>FileName</c> (falling back to <c>vbaproject#&lt;comId&gt;</c> /
    /// <c>VBAProject</c>), and an unsaved document loses its document module. Skipping it prevents
    /// both ghost <c>VBAProject</c> tree flashes and false <c>Save As</c> project renames.
    /// </summary>
    private bool IsTearingDownClosedProject(DispatchObject project, nint comId, string? savedPath)
    {
        if (!string.IsNullOrEmpty(savedPath))
        {
            return false;
        }

        if (comId != 0 && _projectComIdentities.TryGetValue(comId, out var prev))
        {
            if (prev.TearingDown)
            {
                return true;
            }

            if (prev.HadSavedPath)
            {
                return true;
            }

            if (!ProjectReader.IsLocked(project))
            {
                var fallbackName = project.GetString("Name") ?? "VBAProject";

                if (
                    !prev.Display.StartsWith(fallbackName, StringComparison.OrdinalIgnoreCase)
                    && UnsavedWorkbookName(project) is null
                )
                {
                    return true;
                }
            }
        }

        if (!ProjectReader.IsLocked(project))
        {
            using var comps = project.GetObject("VBComponents");

            if (comps is null || (HostApp.Name is "excel" or "word" && comps.GetInt32("Count") == 0))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Resolves a live, unlocked, non-tearing-down <c>VBProject</c> for operations that mutate
    /// project structure (such as <see cref="ImmediateEvaluator"/> mounting its scratch module).
    /// Right after a workbook closes, VBE7 can leave <c>ActiveVBProject</c> pointing at the dying
    /// closed project for a beat, and calling <c>VBComponents.Add</c> on it access-violates inside
    /// <c>VBE7.DLL</c>. Caller owns and disposes the returned <see cref="DispatchObject"/>.
    /// </summary>
    private DispatchObject? ResolveLiveWritableProject()
    {
        try
        {
            var active = _editor.GetObject("ActiveVBProject");

            if (active is not null)
            {
                var activeComId = ProjectReader.ComIdentityOf(active);
                var activeSavedPath = ProjectReader.SavedPathOf(active);

                if (
                    !ProjectReader.IsLocked(active) && !IsTearingDownClosedProject(active, activeComId, activeSavedPath)
                )
                {
                    return active;
                }

                active.Dispose();
            }

            using var projects = _editor.GetObject("VBProjects");
            var count = projects?.GetInt32("Count") ?? 0;
            DispatchObject? fallback = null;

            for (var i = 1; i <= count; i++)
            {
                var candidate = projects!.GetItem(i);

                if (candidate is null)
                {
                    continue;
                }

                var comId = ProjectReader.ComIdentityOf(candidate);
                var savedPath = ProjectReader.SavedPathOf(candidate);

                if (ProjectReader.IsLocked(candidate) || IsTearingDownClosedProject(candidate, comId, savedPath))
                {
                    candidate.Dispose();
                    continue;
                }

                var id = ProjectReader.Identity(candidate).Id;

                if (
                    _shownProject is { Length: > 0 }
                    && string.Equals(id, _shownProject, StringComparison.OrdinalIgnoreCase)
                )
                {
                    fallback?.Dispose();
                    TrySetActiveProject(candidate);
                    return candidate;
                }

                if (fallback is null)
                {
                    fallback = candidate;
                }

                else
                {
                    candidate.Dispose();
                }
            }

            if (fallback is not null)
            {
                TrySetActiveProject(fallback);
            }

            return fallback;
        }

        catch (Exception ex)
        {
            Log.Info($"project: could not resolve live writable project ({ex.GetType().Name})");
            return null;
        }
    }

    private void TrySetActiveProject(DispatchObject project)
    {
        try
        {
            _editor.SetObject("ActiveVBProject", project);
        }

        catch (Exception)
        {
            // Best-effort re-aim when the previous ActiveVBProject is tearing down.
        }
    }

    private void EnsureActiveProjectIsLive()
    {
        using var _ = ResolveLiveWritableProject();

        if (_shownProject is { Length: > 0 } && !_projectNames.ContainsKey(_shownProject))
        {
            _shownProject = ActivePaneSelection()?.ProjectId;
        }
    }

    /// <summary>
    /// Clears transient VBE runtime state (native breakpoints, write baselines, and queued
    /// breakpoint toggles) for a workbook that has closed, so reopening the workbook in the same
    /// session starts clean and allows the UI's persisted breakpoints to re-arm in VBE7 (#637).
    /// </summary>
    private void PruneClosedProjectRuntimeState(string closedProjectId, string closedDisplay)
    {
        _deferredBreakpointRestores.RemoveAll(
            entry => string.Equals(entry.ProjectId, closedProjectId, StringComparison.OrdinalIgnoreCase)
        );

        if (_pendingBreakpointRestores.Count > 0)
        {
            var kept = _pendingBreakpointRestores
                .Where(e => !string.Equals(e.ProjectId, closedProjectId, StringComparison.OrdinalIgnoreCase))
                .ToList();
            _pendingBreakpointRestores.Clear();

            foreach (var entry in kept)
            {
                _pendingBreakpointRestores.Enqueue(entry);
            }
        }

        if (_pendingUserBreakpointToggles.Count > 0)
        {
            var keptToggles = _pendingUserBreakpointToggles
                .Where(e => !string.Equals(e.ProjectId, closedProjectId, StringComparison.OrdinalIgnoreCase))
                .ToList();
            _pendingUserBreakpointToggles.Clear();

            foreach (var entry in keptToggles)
            {
                _pendingUserBreakpointToggles.Enqueue(entry);
            }
        }

        if (
            string.IsNullOrEmpty(closedDisplay)
            || _projectNames.Values.Any(v => string.Equals(v, closedDisplay, StringComparison.OrdinalIgnoreCase))
        )
        {
            return;
        }

        var prefix = closedDisplay + "\0";

        static void RemoveByPrefix<TValue>(Dictionary<string, TValue> map, string keyPrefix)
        {
            foreach (var key in map.Keys
                .Where(k => k.StartsWith(keyPrefix, StringComparison.OrdinalIgnoreCase))
                .ToArray())
            {
                map.Remove(key);
            }
        }

        RemoveByPrefix(_breakpoints, prefix);
        RemoveByPrefix(_writtenModules, prefix);
        RemoveByPrefix(_savedBaselines, prefix);
        RemoveByPrefix(_saidAboutWrite, prefix);
        RemoveByPrefix(_saidAboutConversion, prefix);
    }

    /// <summary>The project whose password prompt needs the native Project Explorer.</summary>
    private string? _nativeExplorerUnlockProject;
    private string? _nativeUnlockPromptCaption;
    private nint _nativeExplorerUnlockPalette;
    private bool _nativeUnlockPromptSeen;

    /// <summary>
    /// VBA exposes Protection as read-only. Its password prompt belongs to the native Project
    /// Explorer. Expand the matching native tree item behind XLIDE's canvas so the VBE presents
    /// its password dialog without replacing the XLIDE editor.
    /// </summary>
    private void OpenNativeExplorerForUnlock(string? display)
    {
        using var project = FindProjectByDisplayName(display);

        if (project is null)
        {
            _editorSurface?.Notify("That VBA project is no longer open.");
            return;
        }

        if (!ProjectReader.IsLocked(project))
        {
            PublishProjects();
            return;
        }

        if (display is null || !ActivateProject(display))
        {
            _editorSurface?.Notify("The locked VBA project could not be selected.");
            return;
        }

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is null || window.GetInt32("Type") != 6)
                {
                    continue;
                }

                _nativeExplorerUnlockProject = ProjectReader.Identity(project).Id;
                _nativeUnlockPromptCaption = $"{project.GetString("Name") ?? "VBAProject"} Password";
                _nativeUnlockPromptSeen = false;
                window.SetBool("Visible", true);
                var caption = window.GetString("Caption") ?? string.Empty;
                _nativeExplorerUnlockPalette = CodePaneTracker.FindTopLevelByCaption(caption);

                if (!NativeProjectUnlock.Expand(_frame, caption, WorkbookDisplayName(project)))
                {
                    CloseNativeExplorerAfterUnlock();
                    _editorSurface?.Notify("The locked project could not be opened in the VBE Project Explorer.");
                }

                return;
            }

            _nativeExplorerUnlockProject = null;
            _editorSurface?.Notify("The VBE Project Explorer is unavailable in this host.");
        }

        catch (Exception ex)
        {
            Log.Error("unlock: native Project Explorer could not be opened", ex);
            CloseNativeExplorerAfterUnlock();
            _editorSurface?.Notify("The VBE Project Explorer could not be opened.");
        }
    }

    private void CloseNativeExplorerAfterUnlock()
    {
        _nativeExplorerUnlockProject = null;
        _nativeUnlockPromptCaption = null;
        _nativeExplorerUnlockPalette = 0;
        _nativeUnlockPromptSeen = false;

        try
        {
            using var windows = _editor.GetObject("Windows");
            var count = windows?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var window = windows!.GetItem(i);

                if (window is not null && window.GetInt32("Type") == 6 && window.GetBool("Visible"))
                {
                    window.SetBool("Visible", false);
                }
            }
        }

        catch (Exception ex)
        {
            Log.Verbose($"unlock: native Project Explorer could not be hidden ({ex.GetType().Name})");
        }

        RefreshSurfacePlacement();
    }

    /// <summary>Return to XLIDE after the native password dialog is accepted or cancelled.</summary>
    private void WatchNativeUnlockPrompt()
    {
        if (_nativeExplorerUnlockProject is null)
        {
            return;
        }

        var prompt = CodePaneTracker.FindTopLevelByCaption(_nativeUnlockPromptCaption ?? string.Empty);

        if (prompt != 0)
        {
            if (!_nativeUnlockPromptSeen)
            {
                _nativeUnlockPromptSeen = true;

                if (_nativeExplorerUnlockPalette != 0)
                {
                    Win32.ShowWindow(_nativeExplorerUnlockPalette, Win32.SwHide);
                }

                // Hiding the palette can move activation back to the frame. Return it to the
                // password dialog and its edit control, so the next keystroke goes there.
                Win32.SetForegroundWindow(prompt);
                var password = Win32.FindWindowEx(prompt, 0, "Edit", null);

                if (password != 0)
                {
                    Win32.SendMessage(prompt, 0x0028, password, 1); // WM_NEXTDLGCTL
                }
            }

            return;
        }

        if (_nativeUnlockPromptSeen)
        {
            // Accept changes Protection; Cancel does not. Both dismiss the prompt, and in both
            // cases the developer should return to XLIDE rather than be stranded in native VBE.
            PublishProjects();

            if (_nativeExplorerUnlockProject is not null)
            {
                CloseNativeExplorerAfterUnlock();
            }
        }
    }

    /// <summary>
    /// What the developer calls a project: its workbook's file name. The project's own name is
    /// almost always the default 'VBAProject', which distinguishes nothing; the file name is how
    /// the companion editor's tree names workbooks too. A workbook never saved has no file name
    /// and raises when asked for one, and keeps the project name instead.
    /// </summary>
    private static string WorkbookDisplayName(DispatchObject project)
    {
        // Through the one reader every caller shares: Word names a saved project's file by its
        // save-time temp, and a display read raw would match nothing after the first save.
        if (ProjectReader.FileNameOf(project) is { } fileName)
        {
            return Path.GetFileName(fileName);
        }

        // A workbook never saved still has a name - the one the host gave it. "Book1" is what
        // the titlebar, the native explorer ("VBAProject (Book1)") and Workbooks("Book1") all
        // say, and the host numbers those unique by construction. Naming these by the PROJECT
        // instead made two new workbooks two identical "VBAProject" rows - the reason the
        // numbering below exists at all - and left Book1 unaddressable through every route,
        // while the refusal promised that "a display name resolves" (#14). The saved case above
        // is already Workbook.Name; this keeps the unsaved case on the same axis.
        return UnsavedWorkbookName(project) ?? project.GetString("Name") ?? "VBAProject";
    }

    /// <summary>
    /// The host's own name for a never-saved workbook ("Book1", "Document1"), read off the
    /// document module's Properties - the road the Properties panel already reads workbook
    /// rows by, so the trust switch stays out of it. The module is found by SHAPE, not name:
    /// "ThisWorkbook" is localized, a string-valued "FullName" property among a document
    /// component's rows is not, and only the workbook's own module carries one. Null when no
    /// component answers the shape, and the caller's project-name fallback is the name these
    /// workbooks had before this existed.
    /// </summary>
    private static string? UnsavedWorkbookName(DispatchObject project)
    {
        try
        {
            using var components = project.GetObject("VBComponents");
            var count = components?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var component = components!.GetItem(i);

                if (component?.GetInt32("Type") != 100)
                {
                    continue;
                }

                if (DocumentPropertyValue(component, "FullName") is not { Length: > 0 })
                {
                    continue; // document-shaped, but a sheet: no FullName row
                }

                if (DocumentPropertyValue(component, "Name") is { Length: > 0 } answer)
                {
                    return answer;
                }
            }
        }

        catch (Exception)
        {
            // A project mid-teardown answers nothing; so does a host with no document modules.
        }

        return null;
    }

    /// <summary>One string-valued row of a document component's Properties, or null - a
    /// component that does not carry the row answers by throwing, and that is an answer.</summary>
    private static string? DocumentPropertyValue(DispatchObject component, string property)
    {
        try
        {
            using var properties = component.GetObject("Properties");
            using var row = properties?.CallObject("Item", property);
            return row?.GetString("Value");
        }

        catch (Exception)
        {
            return null;
        }
    }

    /// <summary>
    /// The project shown under a workbook name, or null when none matches.
    ///
    /// THE NAME THE TREE SHOWED, WHICH IS NOT ALWAYS THE PROJECT'S OWN. Two unsaved workbooks are
    /// both called "VBAProject", so the tree numbers them "VBAProject 01" and "VBAProject 02",
    /// and that is what comes back on a click. Comparing against the project's own name matched
    /// neither, so every caller fell back to the shown project: clicking Sheet1 under either new
    /// workbook opened DebugFixture's Sheet1 instead (reported twice, 2026-08-08).
    ///
    /// This is the one place every route resolves a name through, so the numbering is understood
    /// here rather than at each caller.
    /// </summary>
    private DispatchObject? FindProjectByDisplayName(string? displayName)
    {
        if (string.IsNullOrEmpty(displayName))
        {
            return null;
        }

        // What the tree meant, when the tree is what asked. `_projectNames` is id to the name it
        // was shown under, so reversing it turns a numbered name back into an identity.
        string? wantedId = null;

        foreach (var (id, shown) in _projectNames)
        {
            if (string.Equals(shown, displayName, StringComparison.OrdinalIgnoreCase))
            {
                wantedId = id;
                break;
            }
        }

        /*
         * AN IDENTITY NAMES A PROJECT TOO, and this product hands identities out.
         *
         * `projects` answers a projectId that is the workbook's full path and `projectHolding`
         * returns it to a caller, so the answer to "which workbook holds this module" was an
         * argument this could not match: not a shown name, not a file name. Every caller then took
         * its own fallback - the shown project, or the ACTIVE one - and answered confidently about
         * a workbook nobody asked about. With two workbooks each holding a Helpers that is simply
         * the wrong module, silently (measured 2026-08-11).
         *
         * Nine call sites resolve names through here, several of them `?? ActiveVBProject`, so
         * this is the place to understand every spelling rather than each caller.
         */
        if (wantedId is null)
        {
            foreach (var id in _projectNames.Keys)
            {
                if (string.Equals(id, displayName, StringComparison.OrdinalIgnoreCase))
                {
                    wantedId = id;
                    break;
                }
            }
        }

        // A path nothing has been shown under yet still names a workbook by its file name, which
        // is what an unnumbered display is.
        var byFileName = wantedId is null
            && (displayName.Contains('\\', StringComparison.Ordinal)
                || displayName.Contains('/', StringComparison.Ordinal))
            ? Path.GetFileName(displayName)
            : null;

        try
        {
            using var projects = _editor.GetObject("VBProjects");
            return projects?.FirstItemMatching(project =>
            {
                if (wantedId is not null)
                {
                    return string.Equals(ProjectReader.Identity(project).Id, wantedId, StringComparison.OrdinalIgnoreCase);
                }

                var workbookDisplay = WorkbookDisplayName(project);
                return string.Equals(workbookDisplay, displayName, StringComparison.OrdinalIgnoreCase) || (byFileName is not null && string.Equals(workbookDisplay, byFileName, StringComparison.OrdinalIgnoreCase));
            });
        }

        catch (Exception ex)
        {
            Log.Info($"project: '{displayName}' could not be looked up ({ex.GetType().Name})");
            return null;
        }
    }

    /// <summary>
    /// Closes the editor's own windows for the panels this product replaces.
}
