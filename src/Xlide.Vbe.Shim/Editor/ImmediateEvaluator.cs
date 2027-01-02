using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Evaluates what the developer types in the Immediate panel.
///
/// Design-mode evaluation uses a temporary procedure. Break-mode evaluation is handled by
/// ImmediateReader through the native Immediate window, preserving the paused procedure's scope.
///
/// What is exposed is the ability to add a procedure to the project and run it by name. So a line
/// is compiled by writing it into a module of its own, running it, and taking the module away
/// again. The module's name is not one anybody would choose, so nothing of the developer's is at
/// risk of being replaced by it, and it is removed whether the line succeeded or not.
///
/// This is not available while execution is stopped. Adding a module resets the project, which
/// would end the debugging session the developer is in the middle of, and losing that is a far
/// worse answer than declining.
/// </summary>
internal sealed partial class ImmediateEvaluator
{
    /// <summary>
    /// Name of the module a line is compiled into. Removed after every evaluation.
    ///
    /// A VBA identifier has to start with a letter, so this cannot be given the leading underscores
    /// that would otherwise mark it as not the developer's. The name is chosen to be one nobody
    /// would pick instead. Internal because the session must treat this module as invisible: it
    /// briefly exists, and nothing of it may reach a tab, the explorer, or the editor.
    /// </summary>
    internal const string ScratchModule = Xlide.Vbe.Core.Editor.EphemeralModules.ScratchModule;

    /// <summary>Procedure the module exposes, which is what gets run by name.</summary>
    private const string ScratchProcedure = "XlideImmediateRun";

    /// <summary>
    /// Marks a value that is an error description rather than a result. Control characters cannot
    /// be typed into the panel, so no expression of the developer's can produce this by accident.
    /// </summary>
    private const char ErrorMarker = (char)1;

    /// <summary>Standard module. The editor's own numbering.</summary>
    private const int StandardModule = 1;

    /// <summary>The editor's own numbering again: design, run, break.</summary>
    private const int DesignMode = 2;
    private readonly DispatchObject _editor;

    /// <summary>
    /// Set when an evaluation of ours left the project out of design mode, so the NEXT one can
    /// put it back before deciding it is looking at a debugging session.
    ///
    /// The recovery has to be armed rather than inferred from the mode alone: a developer stopped
    /// at their own breakpoint is also out of design mode, and resetting that would throw away
    /// the session they are in the middle of.
    /// </summary>
    private bool _leftItRunning;

    public ImmediateEvaluator(DispatchObject editor) => _editor = editor;

    /// <summary>
    /// Whether running the line took the project out of design mode.
    ///
    /// True is the failure state, not a normal one. An expression with its own error handler
    /// returns cleanly and the project never moves; a line that will not compile puts the editor's
    /// "Compile error" box up and leaves the project stopped behind it. Unreadable answers false,
    /// deliberately: a reset that cannot be justified is worse than one that is skipped.
    /// </summary>
    private static bool LeftDesignMode(DispatchObject? project)
    {
        try
        {
            var mode = project?.GetInt32("Mode") ?? DesignMode;
            Log.Info($"immediate: project mode is {mode} ({(mode == DesignMode ? "design" : "NOT design")})");
            return mode != DesignMode;
        }

        catch (Exception ex)
        {
            Log.Info($"immediate: the project mode could not be read ({ex.GetType().Name}: {ex.Message})");
            return false;
        }
    }

    /// <summary>
    /// Called when an evaluation has left the project out of design mode, so the caller can put
    /// it back.
    ///
    /// The reset itself is NOT done here. Stopping a project is the editor's own Reset command,
    /// which the session already knows how to execute and which this type has no business
    /// reproducing with COM calls of its own invention. This type's job is to notice.
    /// </summary>
    public Action? StoppedUnexpectedly { get; set; }

    /// <summary>The outcome of one line: what to show, and whether it went wrong.</summary>
    public readonly record struct Result(
        string Text,
        bool Failed,
        bool HasOutput = false,
        bool HostRunUnavailable = false
    );

    /// <summary>
    /// Runs one line.
    ///
    /// A line beginning with a question mark is an expression whose value is wanted, which is the
    /// convention the editor's own Immediate window uses and the one every VBA developer already
    /// has in their fingers. Anything else is a statement, run for its effect.
    /// </summary>
    public Result Evaluate(string line, bool inBreakMode)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(line);

        if (
            line
                .AsSpan()
                .IndexOfAny('\r', '\n')
            >= 0
        )
        {
            return new Result(
                "Immediate evaluation accepts one line at a time; separate multiple statements with ':'.",
                Failed: true
            );
        }

        /*
         * RECOVER FROM OUR OWN MESS FIRST, before deciding this is a debugging session.
         *
         * A line that will not compile raises the editor's "Compile error" box, which owns the
         * host thread until the dialog guard clears it, and leaves the project in RUN mode behind
         * it. From then on every evaluation answered "Not available while execution is stopped",
         * so one mistyped line made the Immediate window useless until somebody thought to press
         * Reset, and the message blamed a debugging session the developer had never started
         * (measured 2026-08-07 with `?((`).
         *
         * The check cannot simply be "not design mode": that is also what a developer stopped at
         * their own breakpoint looks like, and resetting THAT would throw away the session they
         * are in the middle of, which is the one thing worse than declining. So the recovery is
         * armed only when this type is the one that left the project running, and it is
         * disarmed the moment it has been used.
         */
        if (_leftItRunning)
        {
            _leftItRunning = false;
            StoppedUnexpectedly?.Invoke();

            // The mode is read AGAIN, because the caller read it before this recovery ran. Using
            // its answer would decline the very line the recovery was performed for, and the
            // developer would have to type it a second time to find out it works now.
            using var project = _editor.GetObject("ActiveVBProject");
            inBreakMode = LeftDesignMode(project);
        }

        if (inBreakMode)
        {
            return new Result(
                "Scratch evaluation is unavailable while execution is stopped. Use the native Immediate evaluator.",
                Failed: true
            );
        }

        var text = line.Trim();

        /*
         * A LINE THAT CLOSES ITS OWN HOST IS REFUSED, because the evaluator cannot survive it.
         *
         * The line runs as a real procedure IN the active project - that is the whole mechanism
         * described above - so `Workbooks(2).Close False` aimed at that project's own workbook
         * tears the module out from under its executing code, and the editor does not survive
         * the teardown: measured 2026-08-28, one try, one dead Excel, recovery banner and all
         * (#13). The native Immediate window runs its line without materialising a procedure,
         * so the same line is survivable there - this is the mechanism's one sharp edge, and a
         * refusal in words beats a crash that takes unsaved work with it.
         *
         * The shapes named are the honest single-line spellings, workbook-close and host-quit.
         * A two-step evasion - Set w = Workbooks(2), then w.Close - still compiles and still
         * kills, which is why the refusal points at the door's own close instead of pretending
         * to be a parser. `Close #1` is the FILE statement and passes untouched.
         */
        if (SelfDestructive().IsMatch(text))
        {
            return new Result(
                "Closing a workbook or document or quitting the host from here would tear down the very "
                    + "project this line runs in, and the editor does not survive that. Close a "
                    + "file through the door instead: "
                    + "file?action=close&project=<name>&saveChanges=0|1.",
                Failed: true
            );
        }

        var wantsValue = text.StartsWith('?');
        var body = wantsValue ? text[1..].Trim() : text;

        if (body.Length == 0)
        {
            return new Result("Nothing to evaluate.", Failed: true);
        }

        try
        {
            return Run(body, wantsValue);
        }

        catch (Exception ex)
        {
            // The message is the developer's answer, not a diagnostic: a mistyped expression is an
            // ordinary outcome here and belongs in the panel rather than in a log nobody reads.
            Log.Info($"immediate: {body} failed, {ex.Message}");
            return new Result(Describe(ex), Failed: true);
        }
    }

    private Result Run(string body, bool wantsValue)
    {
        using var project = SelectHostProject is not null ? SelectHostProject() : _editor.GetObject("ActiveVBProject");

        if (project is null || Engine.ProjectReader.IsLocked(project))
        {
            return new Result("No unlocked project is open.", Failed: true);
        }

        using var components = project.GetObject("VBComponents");

        if (components is null || (Engine.HostApp.Name is "excel" or "word" && components.GetInt32("Count") == 0))
        {
            return new Result("No project is open.", Failed: true);
        }

        using var application = HostApplication.Find(_editor);

        if (application is null)
        {
            return new Result("The host application could not be reached.", Failed: true, HostRunUnavailable: true);
        }

        if (Engine.HostApp.Name is "project" || application.GetDispId("Run") == DispId.Unknown)
        {
            return new Result(
                "The host application does not expose Application.Run.",
                Failed: true,
                HostRunUnavailable: true
            );
        }

        var fullPath = project is null ? null : Engine.ProjectReader.FileNameOf(project);
        var fileName = string.IsNullOrEmpty(fullPath) ? null : Path.GetFileName(fullPath);
        using var hostDoc = FindHostDocument(application, fileName);
        var wasSavedBefore = TryGetBool(hostDoc, "Saved");
        var autoSaveOn = TryGetBool(hostDoc, "AutoSaveOn") == true;
        var diskStampBefore = TryGetFileStamp(fullPath);

        Remove(components);

        DispatchObject? component;

        using (HoldPanes?.Invoke())
        {
            component = components.CallObject("Add", StandardModule);

            if (component is null)
            {
                return new Result("The project would not accept a scratch module.", Failed: true);
            }

            try
            {
                component.SetString("Name", ScratchModule);

                using var module = component.GetObject("CodeModule");

                if (module is not null)
                {
                    var preCount = module.GetInt32("CountOfLines");

                    if (preCount > 0)
                    {
                        module.Invoke("DeleteLines", 1, preCount);
                    }

                    module.Invoke("AddFromString", Compose(body, wantsValue));
                }
            }

            catch
            {
                try
                {
                    components.InvokeWithObject("Remove", component);
                }

                catch
                { /* best-effort cleanup */ }

                component.Dispose();
                throw;
            }
        }

        using var ownedComponent = component;
        DispatchObject? hostDocAfter = null;
        var notifiedStopped = false;
        bool? savedAfterRun = null;
        var savedToDiskDuringRun = false;
        var savedAsDifferentPath = false;

        var preserveCleanFlag = Engine.HostApp.Name == "excel" && wasSavedBefore == true && !autoSaveOn;

        if (preserveCleanFlag)
        {
            // Keep pre-clean Excel workbooks clean before running so read-only queries (`? 1 + 1`)
            // stay saved while mutating statements (`Range("A1").Value = 99`) naturally flip Saved
            // back to false inside Excel. Never set Document.Saved = True in Word before or after
            // mounting a scratch module: Word's Document.Saved = True desyncs Application.Run so
            // subsequent scratch evaluations silently return Empty.
            TrySetBool(hostDoc, "Saved", true);
        }

        try
        {
            /*
             * NAMED THE WAY THIS HOST NAMES A PROCEDURE, and the hosts do not agree - see
             * HostApp.RunTarget for the three spellings and what each was measured against.
             *
             * Qualifying at all is Excel's doing: the scratch module is added to the editor's
             * ACTIVE VB PROJECT while `Application.Run` resolves an unqualified name against the
             * host's ACTIVE WORKBOOK. With one workbook open those are the same and the
             * difference cannot be seen. With two they can differ, and the evaluation fails with
             * the host's own words about a macro that may not be available in this workbook -
             * true, and unhelpful, because it exists in the other one (2026-08-07).
             */
            var target = Engine.HostApp.RunTarget(fileName, ScratchModule, ScratchProcedure);

            var value = application.CallToString("Run", target);

            // The scratch code marks an error it caught, and the marker cannot be typed.
            if (value.Length > 0 && value[0] == ErrorMarker)
            {
                return new Result(value[1..], Failed: true);
            }

            /*
             * A LINE THAT WILL NOT COMPILE never reaches the error handler above.
             *
             * `On Error GoTo` catches run-time errors, and a syntax error is not one: the project
             * never compiles, so the handler is never installed and the editor puts up its own
             * "Compile error" box instead. Measured 2026-08-07 with `?((`: the box owned the host
             * thread for THIRTEEN SECONDS until the dialog guard cleared it, `Run` then returned
             * an empty string, and this reported a successful evaluation of nothing.
             *
             * The lasting half was worse. The project was left OUT of design mode, and every
             * evaluation after it answered "Not available while execution is stopped" -- so one
             * mistyped line made the Immediate window useless until somebody thought to press
             * Reset, and the message blamed a debugging session the developer had never started.
             *
             * So the mode is checked rather than assumed. Leaving design mode without the handler
             * having answered means the line did not compile, which is reported as the failure it
             * is, and the project is put back so the next line works.
             */
            if (LeftDesignMode(project))
            {
                _leftItRunning = true;
                notifiedStopped = true;
                StoppedUnexpectedly?.Invoke();
                return new Result("The line could not be compiled.", Failed: true);
            }

            var fullPathAfter = project is null ? null : Engine.ProjectReader.FileNameOf(project);
            savedAsDifferentPath = !string.IsNullOrEmpty(fullPathAfter)
                && !string.Equals(fullPath, fullPathAfter, StringComparison.OrdinalIgnoreCase);

            if (savedAsDifferentPath)
            {
                hostDocAfter = FindHostDocument(application, Path.GetFileName(fullPathAfter));
                savedAfterRun = TryGetBool(hostDocAfter, "Saved");
                savedToDiskDuringRun = TryGetFileStamp(fullPathAfter) is not null;
            }

            else
            {
                savedAfterRun = TryGetBool(hostDoc, "Saved");
                var diskStampAfter = TryGetFileStamp(fullPath);
                savedToDiskDuringRun = diskStampBefore is not null
                    && diskStampAfter is not null
                    && diskStampAfter != diskStampBefore;
            }

            // A statement that succeeded says nothing, which is what the editor's own Immediate
            // window does: output belongs to the code (Debug.Print), not to the ceremony. An
            // explicit `? expr` query always has output, even when `expr` evaluates to `""` (#532).
            return wantsValue
                ? new Result(value, Failed: false, HasOutput: true)
                : new Result(string.Empty, Failed: false);
        }

        finally
        {
            try
            {
                /*
                 * THE MODE IS READ FIRST, BEFORE THE CLEAN-UP, because the clean-up is the thing most
                 * likely to throw when the mode is wrong.
                 *
                 * A project stopped inside the scratch procedure will not let its module be removed,
                 * so `Remove` throws, and anything after it in this block never runs. The arming used
                 * to sit after it, so the one case it existed for -- the project left stopped -- was
                 * the one case it never fired in (2026-08-07).
                 */
                if (!notifiedStopped && LeftDesignMode(project))
                {
                    // Armed for the NEXT evaluation, which resets before deciding it is looking at a
                    // debugging session, and reported now as well so the reset can start rather than
                    // waiting for somebody to type again.
                    _leftItRunning = true;
                    StoppedUnexpectedly?.Invoke();
                }

                // Always. A scratch module left behind would be compiled with the project, would appear
                // in the explorer, and would be saved into the workbook. Attempted even when the
                // project was stopped, since the reset above may have already freed it, and a failure
                // here must not replace the answer the developer was waiting for.
                try
                {
                    Remove(components);
                }

                catch (Exception ex)
                {
                    Log.Info($"immediate: the scratch module could not be removed ({ex.GetType().Name})");
                }

                if (!notifiedStopped && !_leftItRunning && !HasScratch(components))
                {
                    var activeDoc = savedAsDifferentPath ? hostDocAfter : hostDoc;

                    if (savedToDiskDuringRun && savedAfterRun == true)
                    {
                        // The evaluated line saved the workbook while XlideImmediateScratch was mounted
                        // (e.g. `ThisWorkbook.Save` or `ActiveWorkbook.SaveAs`). Re-save once now that
                        // the scratch module is gone so the file on disk never retains
                        // XlideImmediateScratch and Saved stays true.
                        TrySaveDocument(activeDoc);
                    }

                    else if (preserveCleanFlag && !savedToDiskDuringRun && savedAfterRun == true)
                    {
                        // Removing the scratch module flipped Saved to false even though the evaluated
                        // expression left the pre-clean Excel workbook clean (e.g. `? 1 + 1`).
                        TrySetBool(activeDoc, "Saved", true);
                    }
                }
            }

            finally
            {
                hostDocAfter?.Dispose();
            }
        }
    }

    /// <summary>
    /// Wraps a line in something the project can compile.
    ///
    /// Always a function, and always with its own error handler. A run-time error in an unhandled
    /// frame is the editor's cue to put up its error dialog and drop into break mode INSIDE the
    /// scratch module, which put the scratch code on the developer's screen with a stopped-line
    /// marker on it. Handled here, the error comes back as a marked value instead, and the panel
    /// shows the language's own message the way it shows any other answer.
    /// </summary>
    private static bool HasScratch(DispatchObject components)
    {
        try
        {
            var count = components.GetInt32("Count");

            for (var i = count; i >= 1; i--)
            {
                using var candidate = components.GetItem(i);

                if (candidate?.GetString("Name") == ScratchModule)
                {
                    return true;
                }
            }
        }

        catch (Exception)
        {
            return true;
        }

        return false;
    }

    private static DispatchObject? FindHostDocument(DispatchObject application, string? display)
    {
        if (string.IsNullOrEmpty(display))
        {
            return null;
        }

        var collection = Engine.HostApp.Name switch
        {
            "excel" => "Workbooks",
            "word" => "Documents",
            _ => null
        };

        if (collection is null)
        {
            return null;
        }

        return FindInCollection(application, collection, display)
            ?? (Engine.HostApp.Name == "word" ? FindInCollection(application, "Templates", display) : null);
    }

    private static DispatchObject? FindInCollection(
        DispatchObject application,
        string collectionProperty,
        string display
    )
    {
        try
        {
            using var items = application.GetObject(collectionProperty);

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
                // Fall back to linear scan when direct lookup raises.
            }

            return items.FirstItemMatching(
                item => string.Equals(item.GetString("Name"), display, StringComparison.OrdinalIgnoreCase)
            );
        }

        catch (Exception)
        {
            return null;
        }
    }

    private static bool? TryGetBool(DispatchObject? obj, string property)
    {
        if (obj is null)
        {
            return null;
        }

        try
        {
            return obj.GetBool(property);
        }

        catch (Exception)
        {
            return null;
        }
    }

    private static void TrySetBool(DispatchObject? obj, string property, bool value)
    {
        if (obj is null)
        {
            return;
        }

        try
        {
            obj.SetBool(property, value);
        }

        catch (Exception)
        {
            // Host documents without a writable boolean property keep their native flag.
        }
    }

    private static void TrySaveDocument(DispatchObject? obj)
    {
        if (obj is null)
        {
            return;
        }

        try
        {
            obj.Invoke("Save");
        }

        catch (Exception ex)
        {
            Log.Info($"immediate: could not re-save clean document after scratch removal ({ex.GetType().Name})");
        }
    }

    private static (long Length, long Ticks)? TryGetFileStamp(string? fullPath)
    {
        if (string.IsNullOrEmpty(fullPath))
        {
            return null;
        }

        try
        {
            var info = new FileInfo(fullPath);
            return info.Exists ? (info.Length, info.LastWriteTimeUtc.Ticks) : null;
        }

        catch (Exception)
        {
            return null;
        }
    }

    private static string Compose(string body, bool wantsValue)
    {
        // Avoid wrapping body in outer parentheses so trailing VBA comments (`'`) do not comment out a closing `)`.
        var work = wantsValue ? $"    {ScratchProcedure} = {body}\r\n" : $"    {body}\r\n";

        return $"Public Function {ScratchProcedure}() As Variant\r\n"
            + "    On Error GoTo Failed\r\n"
            + work
            + "    Exit Function\r\n"
            + "Failed:\r\n"
            + $"    {ScratchProcedure} = Chr$(1) & Err.Description & \" (error \" & Err.Number & \")\"\r\n"
            + "End Function\r\n";
    }

    /// <summary>
    /// The session's pane-tracker hold, taken around each Remove of the scratch module: the
    /// editor pumps messages inside Remove, and the tracker's hook reading panes out of an editor
    /// mid-change is the VBE7 access violation every other remove is held against
    /// (CodePaneTracker.Hold). Null holds nothing, which is what an evaluator with no tracker gets.
    /// </summary>
    public Func<IDisposable>? HoldPanes { get; set; }

    /// <summary>
    /// Optional resolver for a live, unlocked <c>VBProject</c> to mount the temporary scratch
    /// module into. Prevents mounting into a closed workbook's <c>ActiveVBProject</c> during
    /// VBE7's post-close teardown beat.
    /// </summary>
    public Func<DispatchObject?>? SelectHostProject { get; set; }

    private void Remove(DispatchObject components)
    {
        try
        {
            var count = components.GetInt32("Count");

            for (var i = count; i >= 1; i--)
            {
                using var candidate = components.GetItem(i);

                if (candidate?.GetString("Name") == ScratchModule)
                {
                    using (HoldPanes?.Invoke())
                    {
                        components.InvokeWithObject("Remove", candidate);
                    }
                }
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"immediate: the scratch module could not be removed, {ex.Message}");
        }
    }

    /// <summary>
    /// Turns an automation failure into something worth reading.
    ///
    /// A compile error arrives as a failed call with the editor's own message inside it, which is
    /// exactly what the developer needs; the wrapper around it is not.
    /// </summary>
    private static string Describe(Exception ex)
    {
        var message = ex.Message.Trim();
        return message.Length == 0 ? ex.GetType().Name : message;
    }

    /// <summary>
    /// The single-line spellings of "close the document this line runs in" and "quit the host":
    /// Excel workbooks, Word documents, PowerPoint presentations, Access databases, and
    /// Application.Quit / DoCmd.Quit. A variable that happens to share one of those collection
    /// names is over-matched and told why; `Close #1`, the file statement, never is.
    /// </summary>
    [System.Text.RegularExpressions.GeneratedRegex(
        @"\bworkbooks?\s*[(.][^']*?\bclose\b|\bactiveworkbook\s*\.\s*close\b|\bthisworkbook\s*\.\s*close\b"
            + @"|\bdocuments?\s*[(.][^']*?\bclose\b|\bactivedocument\s*\.\s*close\b|\bthisdocument\s*\.\s*close\b"
            + @"|\bpresentations?\s*[(.][^']*?\bclose\b|\bactivepresentation\s*\.\s*close\b"
            + @"|\bclosecurrentdatabase\b|\bdocmd\s*\.\s*quit\b|\bapplication\s*\.\s*quit\b",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase
    )]
    private static partial System.Text.RegularExpressions.Regex SelfDestructive();
}
