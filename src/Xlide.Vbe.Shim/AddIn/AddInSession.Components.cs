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
    /// Forgets one module's findings and redraws. For a module whose text has been replaced behind
    /// the analyzer's back: stale findings outlive their code otherwise, because a live answer is
    /// only accepted while its module is the one on screen.
    /// </summary>
    private void DropFindingsFor(string component, string? projectDisplay)
    {
        var remaining = _findings
            .Where(
                finding =>
                    !(string.Equals(finding.Module, component, StringComparison.OrdinalIgnoreCase)
                        && (projectDisplay is null
                            || string.Equals(
                                DisplayFromProjectId(finding.Project),
                                projectDisplay,
                                StringComparison.OrdinalIgnoreCase
                            )))
            )
            .ToList();

        if (remaining.Count == _findings.Count)
        {
            return;
        }

        Log.Info($"findings: dropped {_findings.Count - remaining.Count} for {component}, its text was replaced");
        _findings = remaining;
        PublishMarkersToSurface();
        PublishFindingsToSurface();
    }

    /// <summary>
    /// Publishes every finding to the surface's panel, across all modules - except the ones the
    /// active-line hold is keeping back, so the panel and the badges never announce a verdict
    /// about a line still being typed.
    /// </summary>
    private void PublishFindingsToSurface()
    {
        // The engine's findings and this session's own - the attribute annotations' drift -
        // in one list, held to the same active-line rule.
        _editorSurface?.ShowFindings(
            [
                .. _findings
                    .Concat(AttributeFindings())
                    .Where(
                        f => !_activeLineHold.Hides(f.Module, f.StartLine, f.EndLine, DisplayFromProjectId(f.Project))
                    )
                    .Select(
                        f => new SurfaceFinding(
                            f.Module,
                            f.Code,
                            f.Message,
                            f.Severity,
                            f.StartLine,
                            f.StartColumn,
                            DisplayFromProjectId(f.Project)
                        )
                    )
            ]
        );
    }

    /// <summary>
    /// What a close request came to. The tab's X does not read this - it either sees its tab go or
    /// sees the question appear - but a script driving the same path has neither, and answering it
    /// a bare true was the same lie the `open` branch beside it was fixed for. `Awaiting` is the
    /// third answer that matters: a confirm on screen is not a close and not a failure, and a
    /// caller told which one it got can answer the question instead of guessing.
    /// </summary>
    internal readonly record struct CloseOutcome(bool Closed, string Detail, string? Awaiting)
    {
        public static CloseOutcome Went(string detail = "closed") => new(true, detail, null);

        public static CloseOutcome Stayed(string detail) => new(false, detail, null);

        public static CloseOutcome Asking(string question) =>
            new(false, "the developer was asked before closing", question);
    }

    /// <summary>
    /// A close asked for by the developer - the tab's X, its middle-click, Ctrl+W, or the tab
    /// menu. A module whose text still differs from the workbook's last saved text does not just
    /// close: the developer is asked first, and the answer comes back through the same message
    /// with a choice on it. "save" saves the workbook - the editor persists all of a workbook's
    /// modules together, so saving the workbook is what saving a module means - and "discard"
    /// writes the saved text back over the module, which is the closest thing to closing without
    /// saving that a document living inside a workbook can have.
    ///
    /// The question gates on the module's OWN text, not the workbook dot. The dot is a workbook
    /// fact and can stand on a sibling's changes; a question here offers a revert of THIS module,
    /// so it is only asked when this module's changes can be named - and therefore reverted.
    /// </summary>
    private enum SaveWorkbookOutcome : byte
    {
        Failed,
        Saved,
        PromptedSaveAs
    }

    private readonly PendingSaveAsCloseTracker _pendingSaveAsClose = new();

    private void AdoptPendingSaveAsCloseRename(string oldId, string oldDisplay, string newId, string newDisplay) =>
        _pendingSaveAsClose.AdoptRename(oldId, oldDisplay, newId, newDisplay);

    private void CancelPendingSaveAsCloseIfUnsaved()
    {
        if (_pendingSaveAsClose.Current is not { } pending)
        {
            return;
        }

        _pendingSaveAsClose.CancelIfUnsaved(HostDocumentHasWritableSavedPath(pending.Display));
    }

    private bool HostDocumentHasWritableSavedPath(string display)
    {
        if (HostDocumentsProperty is null)
        {
            return true;
        }

        try
        {
            using var book = FindWorkbookByDisplay(display);
            return book is not null
                && book.TryGetString("Path", out var docPath)
                && !string.IsNullOrWhiteSpace(docPath)
                && !(book.TryGetBool("ReadOnly", out var isReadOnly) && isReadOnly);
        }

        catch (Exception)
        {
            return false;
        }
    }

    private void TryCompletePendingSaveAsClose()
    {
        if (_pendingSaveAsClose.Current is not { } pending)
        {
            return;
        }

        var projectExists = pending.ProjectId is not { Length: > 0 } pid
            || _projectNames.ContainsKey(pid)
            || ProjectIdFromDisplay(pending.Display) is not null;

        if (!projectExists)
        {
            _pendingSaveAsClose.Clear();
            return;
        }

        var hasWritableSavedPath = HostDocumentHasWritableSavedPath(pending.Display);
        var workbookSaved = hasWritableSavedPath ? WorkbookSaved(pending.Display) : null;
        var hasUnwritten = pending.Targets.Any(
            target => _editorSurface?.HasUnwritten(target.Component, pending.Display) == true
        );
        var hasStandingDialogs = Diagnostics.DialogWatch.Dialogs().Length > 0;

        if (
            _pendingSaveAsClose.Poll(
                projectExists: true,
                hasWritableSavedPath,
                workbookSaved,
                hasUnwritten,
                hasStandingDialogs,
                Environment.TickCount64,
                out var completed
            )
                == PendingSaveAsCloseAction.CompleteAndClose
            && completed is not null
        )
        {
            var closingNames = completed.Targets
                .Select(target => target.Component)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            PruneClosedBaselinesForDisplay(
                completed.Display,
                OpenModulesForDisplayExcluding(completed.Display, closingNames)
            );
            CloseChangeRounds($"saved {completed.Display}");
            ExportForSourceControl(completed.ProjectId ?? ProjectIdFromDisplay(completed.Display));
            Log.Info(
                $"close: {completed.Display} completed Save As; closing {string.Join(", ", completed.Targets.Select(t => t.Component))}"
            );

            foreach (var target in completed.Targets)
            {
                CloseModule(target.Component, target.ProjectDisplay);
            }
        }
    }

    private HashSet<string> OpenModulesForDisplayExcluding(string display, string? excludingComponent) =>
        OpenModulesForDisplayExcluding(
            display,
            string.IsNullOrEmpty(excludingComponent)
                ? null
                : new HashSet<string>(StringComparer.OrdinalIgnoreCase) { excludingComponent }
        );

    private HashSet<string> OpenModulesForDisplayExcluding(string display, HashSet<string>? excludingComponents)
    {
        var keep = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        if (_editorSurface is { } surface)
        {
            foreach (var (mod, proj) in surface.OpenDocuments)
            {
                if (
                    string.Equals(proj, display, StringComparison.OrdinalIgnoreCase)
                    && (excludingComponents is null || !excludingComponents.Contains(mod))
                )
                {
                    keep.Add(mod);
                }
            }
        }

        return keep;
    }

    private CloseOutcome OnModuleCloseRequested(string component, string? projectDisplay, string? action)
    {
        var display = projectDisplay is { Length: > 0 } ? projectDisplay : DisplayFromProjectId(_shownProject);

        // When Close All / Close Others already delegated this workbook to interactive Save As,
        // attach sibling tabs from the same workbook to that pending close instead of popping a
        // second Confirm-Close modal over Save As (#670).
        if (action is null && display is not null && _pendingSaveAsClose.AddTarget(display, component, projectDisplay))
        {
            return CloseOutcome.Stayed($"{display} is waiting for Save As; {component} will close once saved");
        }

        _pendingSaveAsClose.Clear();

        switch (action)
        {
            case "save":
                {
                    if ((_inBreak || EffectiveProjectMode() == BreakMode) && _editorSurface?.HasPendingEdits == true)
                    {
                        if (
                            !TryCommitDeferredBreakEdits(
                                out var blockingModule,
                                out var blockingProject,
                                out var blockingReason
                            )
                        )
                        {
                            _editorSurface.ConfirmBreakEdit(
                                blockingModule ?? component,
                                blockingProject ?? display,
                                blockingReason,
                                followUp: "closeSave",
                                closeModule: component,
                                closeProject: display
                            );
                            return CloseOutcome.Stayed(
                                $"{blockingModule ?? component} has changes that require resetting VBA before saving"
                            );
                        }
                    }

                    else
                    {
                        // Whatever is mid-debounce belongs to the save.
                        _editorSurface?.FlushEdits();
                    }

                    var saveOutcome = display is null
                        ? SaveWorkbookOutcome.Failed
                        : SaveWorkbookOfCore(display, out _, applyAnnotations: true, allowInteractiveSaveAs: true);

                    if (saveOutcome == SaveWorkbookOutcome.PromptedSaveAs)
                    {
                        _pendingSaveAsClose.Start(
                            ProjectIdFromDisplay(display!),
                            display!,
                            component,
                            projectDisplay,
                            Environment.TickCount64
                        );
                        return CloseOutcome.Stayed(
                            $"{display} has not been saved yet; choose a location in Save As to save and close {component}"
                        );
                    }

                    if (saveOutcome != SaveWorkbookOutcome.Saved)
                    {
                        // Closing on a failed save would lose the very thing the developer asked
                        // to keep. The tab stays; the log says why.
                        Log.Warn($"close: {display ?? "the file"} would not save; {component}'s tab stays");
                        return CloseOutcome.Stayed($"{display ?? "the file"} would not save");
                    }

                    PruneClosedBaselinesForDisplay(display!, OpenModulesForDisplayExcluding(display!, component));
                    CloseModule(component, projectDisplay);
                    return CloseOutcome.Went("saved and closed");
                }

            case "discard":
                {
                    // A refused revert still closes the tab, so this is not a failure to report as
                    // one - but it is the difference between "the edits are gone" and "the edits are
                    // still in the module", which a caller cannot see from a closed tab.
                    string? revertRefused = null;

                    if (
                        display is not null
                            && _savedBaselines.TryGetValue(BaselineKey(display, component), out var baseline)
                    )
                    {
                        var nativeNow = _editorSurface?.NativeBaselineOf(component, display)
                            ?? (_writtenModules.TryGetValue(WrittenKey(component, display), out var written)
                                ? written
                                : null);
                        var alreadyMatchesNative = nativeNow is not null
                            && string.Equals(nativeNow, baseline, StringComparison.Ordinal);

                        // The debounced write of the abandoned text must not chase the revert -
                        // this document's write only; a sibling tab's typing keeps its debounce.
                        _editorSurface?.DiscardEdits(component, display);
                        RefreshBreakDebugStatus();

                        if (alreadyMatchesNative)
                        {
                            // Under AutoSave line-leave hold or Break Mode, the abandoned edits
                            // never reached CodeModule; avoid rewriting an already-clean module
                            // so Workbook.Saved stays True and no pointless cloud save triggers (#670).
                            _editorSurface?.Sync(component, display, baseline, clearUnwritten: true);
                        }

                        else
                        {
                            // Discarding means putting the SAVED text back, so a refusal here leaves the
                            // module holding the edits the developer just asked to throw away. Said out
                            // loud, because the tab is about to close over it.
                            if (
                                WriteModule(component, baseline, ProjectIdFromDisplay(display), hostRewrite: true) is {
                                } refused
                            )
                            {
                                _editorSurface?.Notify($"The saved text could not be put back: {refused}");
                                revertRefused = refused;
                            }

                            // The surface may still show the abandoned text. The close below replaces
                            // the document anyway; this covers the close that cannot find a pane, so
                            // whatever stays on screen is the module's truth.
                            ResyncFromModule();
                        }

                        // The findings still describe the text that was just thrown away, and nothing
                        // else will replace them: a live answer is dropped unless its module is still
                        // the one on screen, and this one is about to close. So the panel kept
                        // reporting errors from code that no longer existed (developer, 2026-08-06).
                        //
                        // Dropped rather than recomputed here. Whatever the reverted text really
                        // contains comes back from the next analysis pass, which is the same path that
                        // would have reported it had the module never been opened.
                        DropFindingsFor(component, display);

                        Log.Info($"close: {component} reverted to {display}'s saved text");
                    }

                    else
                    {
                        _editorSurface?.DiscardEdits(component, display);
                        RefreshBreakDebugStatus();

                        // No snapshot to go back to. Closing with the text kept is the only honest
                        // remainder - inventing a revert target would destroy real work.
                        Log.Info($"close: {component} has no saved text to revert to; closing as it is");
                    }

                    CloseModule(component, projectDisplay);
                    return revertRefused is null
                        ? CloseOutcome.Went("discarded and closed")
                        : CloseOutcome.Went($"closed, but the saved text could not be put back: {revertRefused}");
                }

            default:
                {
                    if (display is not null && ModuleDiffersFromSaved(component, display))
                    {
                        Log.Verbose($"close: {component} differs from {display}'s saved text; asking");
                        _editorSurface?.ConfirmClose(component, projectDisplay);
                        return CloseOutcome.Asking("confirm");
                    }

                    CloseModule(component, projectDisplay);
                    return CloseOutcome.Went();
                }
        }
    }

    /// <summary>
    /// Whether a module's current text is known to differ from the workbook's last saved text.
    /// The same comparison the tab dot makes, with the opposite default: unknown is not
    /// different here, because this gates a question whose "Don't Save" performs a revert, and
    /// a revert needs both sides of the difference in hand.
    /// </summary>
    private bool ModuleDiffersFromSaved(string component, string display)
    {
        if (WorkbookSaved(display) == true && _editorSurface?.HasUnwritten(component, display) != true)
        {
            return false;
        }

        var current = _editorSurface?.TextOf(component, display)
            ?? (_writtenModules.TryGetValue(WrittenKey(component, display), out var written) ? written : null);

        return current is not null
            && _savedBaselines.TryGetValue(BaselineKey(display, component), out var baseline)
            && !string.Equals(current, baseline, StringComparison.Ordinal);
    }

    /// <summary>
    /// Saves a workbook by display name, through the same trust-free application route the
    /// Saved flag is read by. False when the workbook cannot be found or the save is refused -
    /// the caller keeps the tab open on false, so it needs the truth, not best effort.
    /// </summary>
    private bool SaveWorkbookOf(string display) => SaveWorkbookOf(display, out _);

    private bool SaveWorkbookOf(
        string display,
        out List<Xlide.Vbe.Core.Scm.ScmLiveModule>? exportedLive,
        bool applyAnnotations = true
    ) =>
        SaveWorkbookOfCore(display, out exportedLive, applyAnnotations, allowInteractiveSaveAs: false)
            == SaveWorkbookOutcome.Saved;

    private SaveWorkbookOutcome SaveWorkbookOfCore(
        string display,
        out List<Xlide.Vbe.Core.Scm.ScmLiveModule>? exportedLive,
        bool applyAnnotations,
        bool allowInteractiveSaveAs
    )
    {
        exportedLive = null;

        try
        {
            using var book = FindWorkbookByDisplay(display);

            if (book is null && HostDocumentsProperty is not null)
            {
                Log.Warn($"close: {display} is not among the application's documents");
                return SaveWorkbookOutcome.Failed;
            }

            var projectId = ProjectIdFromDisplay(display);

            if (book is not null)
            {
                // Never call Workbook.Save directly on a never-saved (Path == "") or read-only
                // (ReadOnly == true) document: Excel silently redirects Workbook.Save to a new copy
                // in Documents (stripping macros as .xlsx for unsaved workbooks, or cloning read-only
                // files into Documents without asking) (#670).
                var hasUnsavedPath = book.TryGetString("Path", out var docPath) && string.IsNullOrWhiteSpace(docPath);
                var isReadOnly = book.TryGetBool("ReadOnly", out var readOnlyFlag) && readOnlyFlag;

                if (hasUnsavedPath || isReadOnly)
                {
                    if (!allowInteractiveSaveAs)
                    {
                        Log.Warn(
                            isReadOnly
                                ? $"save: {display} is read-only; refusing direct Save"
                                : $"save: {display} has never been saved to disk; refusing direct Save"
                        );
                        return SaveWorkbookOutcome.Failed;
                    }

                    if (applyAnnotations && _settings.ApplyAttributesOnSave)
                    {
                        ApplyAnnotationsBeforeSave(projectId);
                    }

                    ActivateProject(display);
                    var saveAsRun = VbeCommands.Execute(_editor, VbeCommands.Command.Save);

                    if (!saveAsRun.Ran)
                    {
                        Log.Warn(
                            $"close: Save As would not open for {(isReadOnly ? "read-only" : "unsaved")} {display} ({saveAsRun.Detail})"
                        );
                        return SaveWorkbookOutcome.Failed;
                    }

                    NoteWorkbookSaveRequested();
                    _resyncPanePolls = Math.Max(_resyncPanePolls, 10);
                    UpdatePolling();
                    Log.Info($"close: opened Save As for {(isReadOnly ? "read-only" : "unsaved")} {display}");
                    return SaveWorkbookOutcome.PromptedSaveAs;
                }

                if (applyAnnotations && _settings.ApplyAttributesOnSave)
                {
                    ApplyAnnotationsBeforeSave(projectId);
                }

                book.Invoke("Save");
            }

            else
            {
                if (applyAnnotations && _settings.ApplyAttributesOnSave)
                {
                    ApplyAnnotationsBeforeSave(projectId);
                }

                // No document to save - Access - so the editor's own Save, which writes the
                // project's modules into the database, the way Ctrl+S in the editor does.
                var ran = VbeCommands.Execute(_editor, VbeCommands.Command.Save);

                if (!ran.Ran)
                {
                    Log.Warn($"close: the editor's Save would not run for {display} ({ran.Detail})");
                    return SaveWorkbookOutcome.Failed;
                }
            }

            InvalidateWorkbookSavedCache(display);
            PruneClosedBaselinesForDisplay(display, OpenModulesForDisplayExcluding(display, excludingComponent: null));
            Log.Info($"close: saved {display}");

            // A SAVE IS A ROUND BOUNDARY. "When I last saved" is already how a developer thinks
            // about a last-good state, so the change log draws its line in the same place. It
            // costs nothing - a round is a divider, not a copy - and it means a log read tomorrow
            // is grouped the way the work actually went.
            CloseChangeRounds($"saved {display}");

            // And the folder follows the save, exactly as it follows Ctrl+S.
            ExportForSourceControl(projectId, out exportedLive);
            return SaveWorkbookOutcome.Saved;
        }

        catch (Exception ex)
        {
            InvalidateWorkbookSavedCache(display);
            Log.Error($"close: {display} could not be saved", ex);
            _hostApp?.Dispose();
            _hostApp = null;
        }

        return SaveWorkbookOutcome.Failed;
    }

    /// <summary>
    /// Closes a module's pane, which is what closing its tab means. The editor activates another
    /// pane afterwards and the surface follows it; closing the last one hides the surface, which
    /// is the empty state there is.
    ///
    /// The pane is looked for in the editor's own open list, never through the component. Reading
    /// a component's pane CREATES one when none is open, so closing that way closes forever: a
    /// second click on a dead tab was conjuring a fresh pane just to destroy it, and the editor
    /// spent a minute churning through the wreckage.
    /// </summary>
    private void CloseModule(string component, string? projectDisplay = null)
    {
        var projectId = ProjectIdFromDisplay(projectDisplay);

        try
        {
            if (CloseThroughObjectModel(component, projectId))
            {
                return;
            }

            // The pane collection would not say, but the tracker already knows which window shows
            // the module, and asking the window to close is exactly what its own close box does.
            // This is what keeps closing alive while the collection is refusing everyone.
            if (_codePanes is not null)
            {
                foreach (var pane in _codePanes.Panes)
                {
                    if (
                        string.Equals(pane.Component, component, StringComparison.OrdinalIgnoreCase)
                        && (projectId is null
                            || pane.Project is null
                            || string.Equals(pane.Project, projectId, StringComparison.OrdinalIgnoreCase))
                        && Win32.IsWindow(pane.Window)
                    )
                    {
                        Win32.PostMessage(pane.Window, Win32.WmClose, 0, 0);
                        Log.Info($"module: asked {component}'s window to close");
                        return;
                    }
                }
            }

            Log.Info($"module: {component} has no open pane to close");
        }

        finally
        {
            // The teardown a close starts finishes AFTER this returns, and its window events
            // can land while a refresh is already mid-flight. The tracker queues those now,
            // but a close is the one moment staleness is guaranteed visible - the tab must
            // leave the strip - so the next few polls re-derive the picture unconditionally
            // rather than trusting the event stream alone.
            _resyncPanePolls = 3;
            _pollsRemaining = Math.Max(_pollsRemaining, (int)(2_000 / DebugPollMilliseconds));
            UpdatePolling();

            // Closing a pane makes the editor activate the next one, and activation takes the
            // keyboard with it. Without this, the second Ctrl+W in a row went to a window the
            // developer cannot see.
            _editorSurface?.Focus();
        }
    }

    /// <summary>Polls that must re-derive the pane picture regardless of events. See CloseModule.</summary>
    private int _resyncPanePolls;

    /// <summary>Closes a module's pane through the editor's own pane list. False when it cannot.</summary>
    private bool CloseThroughObjectModel(string component, string? projectId = null)
    {
        try
        {
            using var panes = _editor.GetObject("CodePanes");
            var count = panes?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                try
                {
                    using var pane = panes!.GetItem(i);
                    using var module = pane?.GetObject("CodeModule");
                    using var owner = module?.GetObject("Parent");

                    if (!string.Equals(owner?.GetString("Name"), component, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    // The tab said which workbook it belongs to; a same-named pane in another
                    // workbook is not the one being closed.
                    if (projectId is not null && owner is not null)
                    {
                        using var collection = owner.GetObject("Collection");
                        using var project = collection?.GetObject("Parent");

                        if (
                            project is not null
                                && !string.Equals(
                                    ProjectReader.Identity(project).Id,
                                    projectId,
                                    StringComparison.OrdinalIgnoreCase
                                )
                        )
                        {
                            continue;
                        }
                    }

                    using var window = pane!.GetObject("Window");
                    window?.Invoke("Close");
                    Log.Info($"module: closed {component}");
                    return true;
                }

                catch (Exception)
                {
                    // A pane that will not answer is already going away.
                }
            }
        }

        catch (Exception ex)
        {
            Log.Info($"module: the pane list would not answer for {component} ({ex.GetType().Name})");
        }

        return false;
    }

    /// <summary>
    /// Adds a component to the active project and opens it: 1 module, 2 class module, 3 form.
    ///
    /// Through the project's own collection rather than a menu, because the operation is the
    /// documented one and it names what it made, which is what lets the new module open at once.
    /// </summary>
    private void InsertComponent(int kind, string? projectName)
    {
        if (kind is not (1 or 2 or 3))
        {
            return;
        }

        using var activityScope = HostActivity.Enter("insertComponent");

        // The page's menu already hides "New UserForm" where MSForms does not exist, but the
        // message is a wire anyone can speak: the refusal has to live where the insert does.
        if (kind == 3 && !HostApp.CarriesMsForms)
        {
            _editorSurface?.Notify($"{HostApp.DisplayName} VBA has no UserForms, so none can be added.");
            return;
        }

        try
        {
            // The workbook the menu was opened on, when it was; the active project otherwise.
            using var project = !string.IsNullOrWhiteSpace(projectName)
                ? FindProjectByDisplayName(projectName)
                : _editor.GetObject("ActiveVBProject");

            if (project is null)
            {
                _editorSurface?.Notify(
                    !string.IsNullOrWhiteSpace(projectName)
                        ? $"No open project named '{projectName}'."
                        : "No active project is available."
                );
                return;
            }

            var actualProjectId = ProjectReader.Identity(project).Id;

            if (ProjectModeOf(actualProjectId) != DesignMode)
            {
                _editorSurface?.Notify(
                    "The component could not be inserted: the project is stopped in the debugger; importing now would reset it. Press Reset, then import again"
                );
                return;
            }

            using var components = project.GetObject("VBComponents");
            using var added = components?.CallObject("Add", kind);
            var name = added?.GetString("Name");

            if (added is not null)
            {
                // Before the change log records the add, so the module is recorded as it was born.
                SeedOptionExplicit(added);
            }

            Log.Info($"project: inserted {name ?? "?"} (kind {kind})");

            // A MODULE ARRIVING IS A CHANGE. Only the write path recorded anything until now, so
            // a module could be added, filled and removed and the log would show the filling with
            // no sign of either end (the owner asked, 2026-08-22).
            if (name is not null && added is not null)
            {
                RecordChange(
                    name,
                    actualProjectId,
                    Core.Changes.ChangeKind.Added,
                    null,
                    ProjectReader.ReadSource(added) ?? string.Empty,
                    componentKind: ComponentKind(kind)
                );
            }

            InvalidateWorkbookSavedCache(DisplayFromProjectId(actualProjectId) ?? projectName);

            if (name is not null)
            {
                var createdDisplay = DisplayFromProjectId(actualProjectId) ?? projectName;
                ShowModule(name, createdDisplay);
            }

            // Not just the analyzer: the strip and the tree both have to hear about it too, and
            // this used to tell only the analyzer - so a module inserted from the page appeared
            // in neither list until something else happened to republish them.
            ComponentsChanged();
        }

        catch (Exception ex)
        {
            Log.Error($"project: a component of kind {kind} could not be inserted", ex);
            _editorSurface?.Notify($"The component could not be inserted: {ex.Message}");
        }
    }

    /// <summary>
    /// Exports a component to a user-chosen file and removes it only if the export succeeds.
    /// Cancelling the Save dialog or hitting an export error leaves the component untouched.
    /// </summary>
    private void ExportAndRemoveComponent(string component, string? projectName)
    {
        if (string.IsNullOrWhiteSpace(component))
        {
            return;
        }

        // Flush any pending editor edits so the exported file contains the latest code.
        _editorSurface?.FlushEdits();

        string actualName;
        int kind;
        string? chosen;

        try
        {
            var projectId = ProjectIdFromDisplay(projectName);

            if (!string.IsNullOrWhiteSpace(projectName) && projectId is null)
            {
                _editorSurface?.Notify($"There is no open project named {projectName}.");
                return;
            }

            using var doomed = FindComponent(component, projectId, out var foundIn);

            if (doomed is null)
            {
                _editorSurface?.Notify(
                    $"There is no module named {component}" + (projectName is null ? "." : $" in {projectName}.")
                );
                return;
            }

            actualName = doomed.GetString("Name") ?? component;
            kind = doomed.GetInt32("Type");

            if (kind == DocumentComponent)
            {
                _editorSurface?.Notify($"{actualName} belongs to the host file and cannot be removed.");
                return;
            }

            if (ProjectModeOf(foundIn ?? projectId) != DesignMode)
            {
                _editorSurface?.Notify(
                    $"{actualName} could not be removed: the project is stopped in the debugger; importing now would reset it. Press Reset, then import again"
                );
                return;
            }

            var exportDisplay = DisplayFromProjectId(foundIn ?? projectId) ?? projectName;
            var pendingBody = _editorSurface?.TryGetPendingDocText(actualName, exportDisplay, out var pendExportRem)
                == true
                ? pendExportRem
                : null;
            var startAt = ResolveDefaultExportFolder(foundIn, projectId);
            var (ext, label) = ExportFilterForKind(kind);

            chosen = FilePicker.Save(
                CodePaneTracker.MainWindow(),
                HostText(
                    "ui.vbide.native.dialog.exportBeforeRemove",
                    "Export {name} before removing",
                    ("name", actualName)
                ),
                [
                    (label, $"*.{ext}"),
                    (HostText("ui.vbide.native.filter.textFile", "Text File"), "*.txt"),
                    (HostText("ui.vbide.native.filter.allFiles", "All Files"), "*.*")
                ],
                $"{actualName}.{ext}",
                ext,
                startAt
            );

            if (chosen is null)
            {
                Log.Info($"project: export-before-remove cancelled for {actualName}");
                _editorSurface?.Notify($"Export cancelled; {actualName} was not removed.");
                return;
            }

            Sync.ModuleSyncService.ExportComponentToFile(doomed, actualName, kind, chosen, pendingBody);
            Log.Info($"project: exported {actualName} to {chosen} before removing");
        }

        catch (Exception ex)
        {
            Log.Error($"project: could not export {component} before removing", ex);
            _editorSurface?.Notify($"Could not export {component} ({ex.Message.Trim()}); it was not removed.");
            return;
        }

        if (RemoveComponent(actualName, projectName) is { } refused)
        {
            _editorSurface?.Notify(
                $"Exported {actualName} to {Path.GetFileName(chosen)}, but could not remove it: {refused}"
            );
            return;
        }

        _editorSurface?.Notify($"Exported {actualName} to {Path.GetFileName(chosen)} and removed it.");
    }

    private readonly List<string> _dragStagingFolders = [];

    private (string Extension, string Label) ExportFilterForKind(int kind) => kind switch
    {
        2 => ("cls", HostText("ui.vbide.native.filter.vbaClassModule", "VBA Class Module")),
        3 => ("frm", HostText("ui.vbide.native.filter.vbaUserForm", "VBA UserForm")),
        DocumentComponent => ("cls", HostText("ui.vbide.native.filter.vbaDocumentModule", "VBA Document Module")),
        _ => ("bas", HostText("ui.vbide.native.filter.vbaStandardModule", "VBA Standard Module"))
    };

    private string? ResolveDefaultExportFolder(string? foundIn, string? projectId)
    {
        var ownerProjectId = foundIn ?? projectId ?? _shownProject ?? string.Empty;
        var remembered = LoadSyncSettings().For(ownerProjectId).Folder;

        if (remembered is { Length: > 0 } && Directory.Exists(remembered))
        {
            return remembered;
        }

        if (foundIn is { Length: > 0 } && Path.IsPathRooted(foundIn))
        {
            var bookDir = Path.GetDirectoryName(foundIn);

            if (!string.IsNullOrEmpty(bookDir) && Directory.Exists(bookDir))
            {
                return bookDir;
            }
        }

        return null;
    }

    private void ExportComponent(string component, string? projectName)
    {
        if (string.IsNullOrWhiteSpace(component))
        {
            return;
        }

        _editorSurface?.FlushEdits();

        try
        {
            var projectId = ProjectIdFromDisplay(projectName);

            if (!string.IsNullOrWhiteSpace(projectName) && projectId is null)
            {
                _editorSurface?.Notify($"There is no open project named {projectName}.");
                return;
            }

            using var target = FindComponent(component, projectId, out var foundIn);

            if (target is null)
            {
                _editorSurface?.Notify(
                    $"There is no module named {component}" + (projectName is null ? "." : $" in {projectName}.")
                );
                return;
            }

            var actualName = target.GetString("Name") ?? component;
            var kind = target.GetInt32("Type");
            var (ext, label) = ExportFilterForKind(kind);
            var startAt = ResolveDefaultExportFolder(foundIn, projectId);
            var chosen = FilePicker.Save(
                CodePaneTracker.MainWindow(),
                HostText("ui.vbide.native.dialog.exportModule", "Export {name}", ("name", actualName)),
                [
                    (label, $"*.{ext}"),
                    (HostText("ui.vbide.native.filter.textFile", "Text File"), "*.txt"),
                    (HostText("ui.vbide.native.filter.allFiles", "All Files"), "*.*")
                ],
                $"{actualName}.{ext}",
                ext,
                startAt
            );

            if (chosen is null)
            {
                Log.Info($"project: export cancelled for {actualName}");
                return;
            }

            var exportOnlyDisplay = DisplayFromProjectId(foundIn ?? projectId) ?? projectName;
            var pendingExportBody = _editorSurface?.TryGetPendingDocText(
                actualName,
                exportOnlyDisplay,
                out var pendExportOnly
            )
                == true
                ? pendExportOnly
                : null;
            Sync.ModuleSyncService.ExportComponentToFile(target, actualName, kind, chosen, pendingExportBody);
            Log.Info($"project: exported {actualName} to {chosen}");
            _editorSurface?.Notify($"Exported {actualName} to {Path.GetFileName(chosen)}.");
        }

        catch (Exception ex)
        {
            Log.Error($"project: could not export {component}", ex);
            _editorSurface?.Notify($"Could not export {component} ({ex.Message.Trim()}).");
        }
    }

    /// <summary>
    /// Copies an exportable VBA component (Standard Module, Class Module, or UserForm) from one
    /// open project into another via a temporary export + VBComponents.Import (#493). VBE's
    /// native importer preserves existing modules on name collision by auto-renaming the copy.
    /// </summary>
    private void CopyComponentToProject(string component, string? sourceProject, string targetProject)
    {
        if (string.IsNullOrWhiteSpace(component) || string.IsNullOrWhiteSpace(targetProject))
        {
            return;
        }

        _editorSurface?.FlushEdits();

        var stagingFolder = string.Empty;

        try
        {
            var sourceProjectId = ProjectIdFromDisplay(sourceProject);

            if (!string.IsNullOrWhiteSpace(sourceProject) && sourceProjectId is null)
            {
                _editorSurface?.Notify($"There is no open project named {sourceProject}.");
                return;
            }

            using var sourceComp = FindComponent(component, sourceProjectId, out var resolvedSourceProjectId);

            if (sourceComp is null)
            {
                _editorSurface?.Notify(
                    $"There is no module named {component}" + (sourceProject is null ? "." : $" in {sourceProject}.")
                );
                return;
            }

            var kind = sourceComp.GetInt32("Type");

            if (kind is not (1 or 2 or 3))
            {
                _editorSurface?.Notify(
                    "Only standard modules, class modules, and UserForms can be copied between projects."
                );
                return;
            }

            if (kind == 3 && !HostApp.CarriesMsForms)
            {
                _editorSurface?.Notify($"{HostApp.DisplayName} VBA has no UserForms, so {component} cannot be copied.");
                return;
            }

            using var destProj = FindProjectByDisplayName(targetProject);

            if (destProj is null)
            {
                _editorSurface?.Notify($"There is no open project named {targetProject}.");
                return;
            }

            if (destProj.GetInt32("Protection") == 1)
            {
                _editorSurface?.Notify($"{targetProject} is locked and cannot accept copied modules.");
                return;
            }

            var actualName = sourceComp.GetString("Name") ?? component;
            var destProjectId = ProjectReader.Identity(destProj).Id;

            if (ProjectModeOf(destProjectId) != DesignMode)
            {
                _editorSurface?.Notify(
                    $"Could not copy {actualName} to {targetProject} (the project is stopped in the debugger; importing now would reset it. Press Reset, then import again)."
                );
                return;
            }

            if (
                string.Equals(
                    resolvedSourceProjectId ?? sourceProjectId,
                    destProjectId,
                    StringComparison.OrdinalIgnoreCase
                )
            )
            {
                return;
            }

            using var destComponents = destProj.GetObject("VBComponents");

            if (destComponents is null)
            {
                _editorSurface?.Notify($"Could not access components in {targetProject}.");
                return;
            }

            // Snapshot existing names so we can identify the exact imported name (including VBE auto-rename).
            var beforeNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var beforeCount = destComponents.GetInt32("Count");

            for (var i = 1; i <= beforeCount; i++)
            {
                using var existing = destComponents.GetItem(i);
                var existingName = existing?.GetString("Name");

                if (!string.IsNullOrEmpty(existingName))
                {
                    beforeNames.Add(existingName);
                }
            }

            var (ext, _) = ExportFilterForKind(kind);
            stagingFolder = Path.Combine(Path.GetTempPath(), $"xlide-copy-{Guid.NewGuid():N}");
            Directory.CreateDirectory(stagingFolder);
            var tempFile = Path.Combine(stagingFolder, $"{actualName}.{ext}");

            // Native VBE Import always reads files in the system's active Windows ANSI code page
            // (e.g., CP932 on Japanese Windows, CP936 on Simplified Chinese Windows), not UTF-8.
            // Exporting via native VBComponent.Export writes the exact native ANSI bytes (and .frx
            // sidecar for UserForms) so VBComponents.Import preserves non-Latin characters without
            // mojibake (#515).
            sourceComp.Invoke("Export", tempFile);
            destComponents.Invoke("Import", tempFile);

            string? importedName = null;
            string? importedSource = null;
            var afterCount = destComponents.GetInt32("Count");

            for (var i = 1; i <= afterCount; i++)
            {
                using var candidate = destComponents.GetItem(i);
                var candidateName = candidate?.GetString("Name");

                if (
                    candidate is not null
                        && !string.IsNullOrEmpty(candidateName)
                        && !beforeNames.Contains(candidateName)
                )
                {
                    importedName = candidateName;
                    importedSource = ProjectReader.ReadSource(candidate) ?? string.Empty;
                    break;
                }
            }

            if (importedName is not null)
            {
                RecordChange(
                    importedName,
                    destProjectId,
                    Core.Changes.ChangeKind.Added,
                    null,
                    importedSource ?? string.Empty,
                    componentKind: ComponentKind(kind)
                );
            }

            var destDisplay = DisplayFromProjectId(destProjectId) ?? targetProject;
            InvalidateWorkbookSavedCache(destDisplay);
            ComponentsChanged();

            var label = importedName is not null
                && !string.Equals(importedName, actualName, StringComparison.OrdinalIgnoreCase)
                ? $"Copied {actualName} to {destDisplay} as {importedName}."
                : $"Copied {actualName} to {destDisplay}.";
            Log.Info($"project: {label}");
            _editorSurface?.Notify(label);
        }

        catch (Exception ex)
        {
            Log.Error($"project: could not copy {component} to {targetProject}", ex);
            _editorSurface?.Notify($"Could not copy {component} to {targetProject} ({ex.Message.Trim()}).");
        }

        finally
        {
            if (stagingFolder.Length > 0)
            {
                try
                {
                    if (Directory.Exists(stagingFolder))
                    {
                        Directory.Delete(stagingFolder, recursive: true);
                    }
                }

                catch (Exception)
                {
                    // Best-effort temp cleanup.
                }
            }
        }
    }

    private ReferenceMapResult? BuildProjectReferenceMap(string? projectName, out string? error)
    {
        error = null;
        _editorSurface?.FlushEdits();

        using var project = !string.IsNullOrWhiteSpace(projectName)
            ? FindProjectByDisplayName(projectName)
            : _editor.GetObject("ActiveVBProject");

        if (project is null)
        {
            error = !string.IsNullOrWhiteSpace(projectName)
                ? $"There is no open project named {projectName}."
                : "No active VBA project is available.";
            return null;
        }

        if (project.GetInt32("Protection") == 1)
        {
            error = $"{projectName ?? "This project"} is locked.";
            return null;
        }

        var id = ProjectReader.Identity(project).Id;
        var display = DisplayFromProjectId(id) ?? projectName ?? project.GetString("Name") ?? "VBAProject";
        var sources = new List<ReferenceMapSourceModule>();
        using var components = project.GetObject("VBComponents");
        var count = components?.GetInt32("Count") ?? 0;

        for (var i = 1; i <= count; i++)
        {
            using var comp = components!.GetItem(i);

            if (comp is null)
            {
                continue;
            }

            var name = comp.GetString("Name");

            if (string.IsNullOrWhiteSpace(name))
            {
                continue;
            }

            var kind = comp.GetInt32("Type");
            var source = _editorSurface?.TryGetPendingDocText(name, display, out var pendingMapSource) == true
                ? pendingMapSource
                : ProjectReader.ReadSource(comp) ?? string.Empty;
            sources.Add(new ReferenceMapSourceModule(name, kind, source));
        }

        return ReferenceMapBuilder.Build(display, sources);
    }

    private void OnReferenceMapRequested(int requestId, string? projectName)
    {
        try
        {
            var map = BuildProjectReferenceMap(projectName, out var error);
            _editorSurface?.SendReferenceMap(requestId, map, error);
        }

        catch (Exception ex)
        {
            Log.Error("referenceMap: build failed", ex);
            _editorSurface?.SendReferenceMap(requestId, null, ex.Message.Trim());
        }
    }

    private void OnSaveReferenceMapRequested(string projectName, string ext, string content)
    {
        try
        {
            var cleanExt = ext
                .TrimStart('.')
                .ToLowerInvariant() switch
            {
                "md" => "md",
                "mmd" => "mmd",
                "json" => "json",
                "csv" => "csv",
                _ => "txt"
            };
            var filterLabel = cleanExt switch
            {
                "md" => HostText("ui.vbide.native.filter.markdownFile", "Markdown File"),
                "mmd" => HostText("ui.vbide.native.filter.mermaidDiagram", "Mermaid Diagram"),
                "json" => HostText("ui.vbide.native.filter.jsonFile", "JSON File"),
                "csv" => HostText("ui.vbide.native.filter.csvFile", "CSV File"),
                _ => HostText("ui.vbide.native.filter.textFile", "Text File")
            };
            var baseName = Path.GetFileNameWithoutExtension(projectName);
            var safeBase = string.Concat(
                baseName.Select(
                    ch => Path
                        .GetInvalidFileNameChars()
                        .Contains(ch)
                        ? '_'
                        : ch
                )
            );

            if (string.IsNullOrWhiteSpace(safeBase))
            {
                safeBase = "project";
            }

            var chosen = FilePicker.Save(
                CodePaneTracker.MainWindow(),
                HostText(
                    "ui.vbide.native.dialog.saveRefMap",
                    "Save Reference Map ({project})",
                    ("project", projectName)
                ),
                [
                    (filterLabel, $"*.{cleanExt}"),
                    (HostText("ui.vbide.native.filter.textFile", "Text File"), "*.txt"),
                    (HostText("ui.vbide.native.filter.allFiles", "All Files"), "*.*")
                ],
                $"{safeBase}_reference_map.{cleanExt}",
                cleanExt,
                ResolveDefaultExportFolder(null, ProjectIdFromDisplay(projectName))
            );

            if (chosen is null)
            {
                return;
            }

            // Emit UTF-8 BOM for .csv so Excel on non-ASCII Windows locales (such as Japanese
            // Shift-JIS / CP932) opens exported CSV files without garbled text; keep BOM-free
            // UTF-8 for Markdown, Mermaid, JSON, and plain text tools.
            var encoding = new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: cleanExt == "csv");
            File.WriteAllText(chosen, content, encoding);
            Log.Info($"referenceMap: saved to {chosen}");
            _editorSurface?.Notify($"Saved reference map to {Path.GetFileName(chosen)}.");
        }

        catch (Exception ex)
        {
            Log.Error("referenceMap: save failed", ex);
            _editorSurface?.Notify($"Could not save reference map ({ex.Message.Trim()}).");
        }
    }

    /// <summary>
    /// Removes a component and everything this session was still holding on its behalf.
    ///
    /// The COM call is one line; the rest is why this is a method. A component that goes leaves
    /// four kinds of record behind, and each one that survives is a lie about a module that no
    /// longer exists: the page's unwritten edits, this session's baseline of what it last wrote,
    /// the breakpoints recorded against its lines, and the properties panel's target.
    ///
    /// The unwritten edits are DISCARDED rather than flushed, and the order matters. Pruning a
    /// closed document flushes its pending text, which is right for a tab being closed and wrong
    /// here: the write would land on a component that is already gone, and it reaches WriteModule,
    /// which complains to the developer about a module they just deleted. So the edits are dropped
    /// before the removal, not left for the prune that follows it.
    ///
    /// A document module is refused rather than attempted. ThisWorkbook and a sheet's code belong
    /// to the workbook and the host answers Remove on them with a bare HRESULT.
    ///
    /// Returns null when the component is gone, and why it is not otherwise. The same shape the
    /// write and show routes were given this release, and for the same reason: a refusal that only
    /// reaches the log is a refusal the caller reports as success.
    /// </summary>
    private string? RemoveComponent(string component, string? projectName)
    {
        if (string.IsNullOrWhiteSpace(component))
        {
            return "no module was named";
        }

        using var activityScope = HostActivity.Enter("removeComponent", component);

        try
        {
            var projectId = ProjectIdFromDisplay(projectName);

            if (!string.IsNullOrWhiteSpace(projectName) && projectId is null)
            {
                Log.Warn($"project: open project {projectName} was not found for removal of {component}");
                return $"There is no open project named {projectName}.";
            }

            using var doomed = FindComponent(component, projectId, out var foundIn);

            if (doomed is null)
            {
                Log.Warn(
                    $"project: nothing named {component} to remove"
                        + (projectName is null ? string.Empty : $" in {projectName}")
                );
                return $"There is no module named {component} to remove"
                    + (projectName is null ? "." : $" in {projectName}.");
            }

            // Read back the name the host holds rather than trusting the one the tree sent: the
            // messages below name what was actually removed, and the editor unifies identifier
            // case, so the two can differ in spelling.
            var removed = doomed.GetString("Name") ?? component;

            if (doomed.GetInt32("Type") == DocumentComponent)
            {
                Log.Warn($"project: {removed} is a document module and cannot be removed");
                return $"{removed} belongs to the host file and cannot be removed.";
            }

            if (ProjectModeOf(foundIn ?? projectId) != DesignMode)
            {
                return $"{removed} could not be removed: the project is stopped in the debugger; importing now would reset it. Press Reset, then import again";
            }

            var owner = DisplayFromProjectId(foundIn ?? projectId);

            // Before the component goes, so the prune that follows finds nothing to write back.
            _editorSurface?.DiscardEdits(removed, owner);

            var removedProjectId = foundIn ?? projectId;
            using var project = FindProjectByDisplayName(removedProjectId ?? owner);
            using var components = project?.GetObject("VBComponents");

            if (components is null)
            {
                Log.Warn($"project: {removed} could not be removed, the project would not open its components");
                return $"{removed} could not be removed: the project would not open its component list.";
            }

            // WHAT IT HELD, read while it still exists. A removal is the one change whose "before"
            // cannot be recovered afterwards, which makes it the one most worth having.
            var lastWords = ProjectReader.ReadSource(doomed);
            var lastKind = ComponentKind(doomed.GetInt32("Type"));

            // Remove takes the COMPONENT, not an index. The pane tracker is held for it: the
            // editor pumps messages inside Remove, and a refresh taken then reads panes out of an
            // editor mid-change (CodePaneTracker.Hold).
            using (HoldCodePanes())
            {
                components.InvokeWithObject("Remove", doomed);
            }

            RecordChange(
                removed,
                foundIn ?? projectId,
                Core.Changes.ChangeKind.Removed,
                lastWords,
                null,
                componentKind: lastKind
            );

            // The bare-name key as well as the workbook-qualified one: a baseline recorded before
            // the workbook could be told is keyed without it, and the same fallback AdoptRename
            // walks for a rename applies to a removal.
            var removedProject = foundIn ?? projectId;
            var removeBareKey = removedProject is null
                || string.Equals(removedProject, _shownProject, StringComparison.OrdinalIgnoreCase);
            var keysToRemove = removeBareKey
                ? new[]
                {
                    WrittenKey(removed, owner),
                    WrittenKey(removed, null)
                }
                : [WrittenKey(removed, owner)];

            foreach (var key in keysToRemove)
            {
                _writtenModules.Remove(key);
                _breakpoints.Remove(key);
                _saidAboutWrite.Remove(key);
                _saidAboutConversion.Remove(key);
            }

            if (owner is not null)
            {
                _savedBaselines.Remove(BaselineKey(owner, removed));
            }

            DropFindingsFor(removed, owner);

            // Purge any queued/deferred breakpoint restores or toggles for the removed module so
            // a later module added with the same name never inherits stale restores.
            if (_pendingBreakpointRestores.Count > 0)
            {
                var keepPending = _pendingBreakpointRestores
                    .Where(
                        entry =>
                            !(string.Equals(entry.Component, removed, StringComparison.OrdinalIgnoreCase)
                                && (removedProject is null
                                    || string.Equals(
                                        entry.ProjectId,
                                        removedProject,
                                        StringComparison.OrdinalIgnoreCase
                                    )))
                    )
                    .ToList();
                _pendingBreakpointRestores.Clear();

                foreach (var entry in keepPending)
                {
                    _pendingBreakpointRestores.Enqueue(entry);
                }
            }

            _deferredBreakpointRestores.RemoveAll(
                entry => string.Equals(entry.Component, removed, StringComparison.OrdinalIgnoreCase)
                    && (removedProject is null
                        || string.Equals(entry.ProjectId, removedProject, StringComparison.OrdinalIgnoreCase))
            );

            if (_pendingUserBreakpointToggles.Count > 0)
            {
                var keepToggles = _pendingUserBreakpointToggles
                    .Where(
                        entry =>
                            !(string.Equals(entry.Component, removed, StringComparison.OrdinalIgnoreCase)
                                && (removedProject is null
                                    || string.Equals(
                                        entry.ProjectId,
                                        removedProject,
                                        StringComparison.OrdinalIgnoreCase
                                    )))
                    )
                    .ToList();
                _pendingUserBreakpointToggles.Clear();

                foreach (var entry in keepToggles)
                {
                    _pendingUserBreakpointToggles.Enqueue(entry);
                }
            }

            if (
                _returnAfterDeferredRestore is { } savedReturn
                && string.Equals(savedReturn.Component, removed, StringComparison.OrdinalIgnoreCase)
                && (removedProject is null
                    || string.Equals(savedReturn.ProjectId, removedProject, StringComparison.OrdinalIgnoreCase))
            )
            {
                _returnAfterDeferredRestore = null;
            }

            if (
                _selectionToPutBack is { } savedSel
                && string.Equals(savedSel.Component, removed, StringComparison.OrdinalIgnoreCase)
                && (removedProject is null
                    || string.Equals(_shownProject, removedProject, StringComparison.OrdinalIgnoreCase))
            )
            {
                _selectionToPutBack = null;
            }

            Sync.ModuleSyncService.InvalidateExportedHeaders(foundIn ?? projectId, removed);
            InvalidateWorkbookSavedCache(owner);

            Log.Info($"project: removed {removed}" + (owner is null ? string.Empty : $" from {owner}"));

            // A FORM'S DESIGNER TAB GOES WITH THE FORM. Nothing collected it here, so a removed
            // form left its tab standing over a canvas describing something that no longer
            // exists - and the next request for it published a reason onto the canvas instead
            // ("EntryForm2 has no designer", reported by the owner 2026-08-16, which is what a
            // form mid-teardown answers). The collector already exists for the case where a
            // request FINDS OUT; a removal knows, so it says so.
            CloseDesignerTab(removed, owner);

            // The strip, the tree, the analyzer and the Properties panel, the same four that an
            // insert has to tell. The panel used to be cleared by hand right here, which covered
            // this route and no other: PublishProperties drops a missing aim itself now, so a
            // removal through any path leaves it honest.
            ComponentsChanged();
            return null;
        }

        catch (Exception ex)
        {
            Log.Error($"project: {component} could not be removed", ex);
            return $"{component} could not be removed: {ex.Message}";
        }
    }

    /// <summary>
    /// Shows a module: the editor's active pane is set to it, and the surface is told to show it.
    ///
    /// Both are told directly. Show creates and displays a pane, but it does not reliably
    /// activate one that is already open behind another, and an activation that does not happen
    /// produces no window event and therefore, before this, no switch: clicking a tab did
    /// nothing exactly when both modules were already open. The active pane matters because the
    /// run and debug commands act on it; the surface matters because it is what the developer
    /// sees; neither is left to depend on the editor choosing to move a window.
    ///
    /// Returns null when the module is on screen, or why it is not otherwise.
    /// </summary>
    private string? ShowModule(string component, string? projectDisplay = null, bool native = true)
    {
        try
        {
            // What the page last heard, so the end of this can tell whether it has heard anything.
            var listBefore = _lastModulesKey;

            // The tree says which workbook it means; a bare name resolves shown-project-first.
            var projectId = ProjectIdFromDisplay(projectDisplay);
            var switching = !string.Equals(_editorSurface?.Module, component, StringComparison.OrdinalIgnoreCase)
                || (projectId is not null
                    && !string.Equals(_shownProject, projectId, StringComparison.OrdinalIgnoreCase));

            // Before the document changes underneath them. Defer any breakpoint restores on the
            // outgoing module when switching panes so a posted ToggleBreakpoint does not land in
            // the newly activated pane.
            if (switching)
            {
                _deferBreakpointRestoresDuringFlush = true;
            }

            try
            {
                _editorSurface?.FlushEdits();
            }

            finally
            {
                _deferBreakpointRestoresDuringFlush = false;
            }

            using var pane = FindCodePane(component, projectId);

            if (pane is null)
            {
                if (switching && _editorSurface?.Module is { } stillModule && _deferredBreakpointRestores.Count > 0)
                {
                    var resumed = false;

                    for (var index = _deferredBreakpointRestores.Count - 1; index >= 0; index--)
                    {
                        var entry = _deferredBreakpointRestores[index];

                        if (
                            string.Equals(entry.Component, stillModule, StringComparison.OrdinalIgnoreCase)
                            && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                        )
                        {
                            _pendingBreakpointRestores.Enqueue(entry);
                            _deferredBreakpointRestores.RemoveAt(index);
                            resumed = true;
                        }
                    }

                    if (resumed)
                    {
                        UpdatePolling();
                    }
                }

                Log.Warn(
                    $"modules: nothing named {component} to show"
                        + (projectDisplay is null ? string.Empty : $" in {projectDisplay}")
                );
                return $"no module named {component}"
                    + (projectDisplay is null ? string.Empty : $" in {projectDisplay}");
            }

            // Showing a pane, or making one active, shows the editor's whole window with it.
            // `native` is false for the one caller that must not: see ModuleRequested.
            if (native)
            {
                pane.Invoke("Show");

                try
                {
                    _editor.SetObject("ActiveCodePane", pane);
                }

                catch (Exception ex)
                {
                    Log.Info($"modules: {component} could not be made the active pane ({ex.GetType().Name})");
                }

                _hostCaretFollow.CancelFollow();
                RecordHostCaretBaselineFromActivePane();
            }

            if (_editorSurface?.Module != component || projectId is not null && _shownProject != projectId)
            {
                ShowModuleInSurface(component, projectId);
            }

            if (_inBreak)
            {
                var paneLine = 1;

                try
                {
                    Span<int> sel = stackalloc int[4];
                    pane.InvokeInt32s("GetSelection", sel);

                    if (sel[0] >= 1)
                    {
                        paneLine = sel[0];
                    }
                }

                catch
                {
                    // Fall back to line 1 when selection cannot be read.
                }

                NoteBreakSurfaceNavigation(projectId, component, paneLine);
            }

            /*
             * AN ASKED-FOR MODULE ALWAYS REACHES THE PAGE AS A LIST, even when nothing moved here.
             *
             * The strip goes out on change only, and asking for the module the host already has
             * active changes nothing, so nothing was sent - and a page that had come to show
             * something else stayed on it. The page and the host then disagree about which module
             * is on screen, every provider refuses ("Rename works in the module the editor is
             * showing"), and the one gesture that should put it right, opening that module from
             * the tree or through the api, did nothing at all. Made on purpose by revealing a twin
             * workbook's Helpers on the page alone: opening RenameFixture's Helpers, which the host
             * already had active, left the page on the twin and the rename refused (2026-09-23).
             * The 0.20.0 gate's fifth run ended in that same refusal once; what put its page out of
             * step is not known, and a refused rename now says in the log what each side held.
             *
             * A list the page has already had, sent again, is heard: the page reveals whatever a
             * list names active. Only when this call has not already sent one, so an activation
             * that did move something still costs one list.
             */
            _activeDesignerTab = null;
            _activeHistoryTab = null;
            _activePqTab = null;

            if (_lastModulesKey == listBefore)
            {
                _lastModulesKey = null;
            }

            PublishModules();

            // Activating the native pane moved keyboard focus onto it, and the developer is not
            // looking at it. Without this, the shortcut that switches module works exactly once.
            // Pair synchronous Focus() with ScheduleReclaimStolenFocus() so any deferred VBE7 MDI
            // focus settle after pane.Invoke("Show") is reclaimed on the next message-loop turn (#687).
            if (native)
            {
                _editorSurface?.Focus();
                ScheduleReclaimStolenFocus();
            }

            return null;
        }

        catch (Exception ex)
        {
            Log.Error($"modules: {component} could not be shown", ex);
            return $"{component} could not be shown: {ex.Message}";
        }
    }

    /// <summary>
    /// The project of the editor's own active pane, when its component carries this name. The
    /// caption-matched pane picture cannot tell two same-named modules apart; the object
    /// model's ActiveCodePane names both its component and its project without a caption.
    /// </summary>
    private string? ActivePaneOwner(string component)
    {
        try
        {
            using var active = _editor.GetObject("ActiveCodePane");
            using var module = active?.GetObject("CodeModule");
            using var found = module?.GetObject("Parent");

            if (
                found?.GetString("Name") is not { } name
                || !string.Equals(name, component, StringComparison.OrdinalIgnoreCase)
            )
            {
                return null;
            }

            using var collection = found.GetObject("Collection");
            using var project = collection?.GetObject("Parent");
            return project is null ? null : ProjectReader.Identity(project).Id;
        }

        catch (Exception)
        {
            // No active pane, or an editor mid-teardown: the ambiguity simply stands.
            return null;
        }
    }

    /// <summary>Finds a component by name across every open project, or null when there is none.</summary>
    private DispatchObject? FindComponent(string component) => FindComponent(component, null, out _);

    /// <summary>
    /// The component carrying this name - within one project when its identity is given, in
    /// whichever project answers first otherwise. The identity of the owning project comes back
    /// either way, which is how the session learns what "shown" means in a world where two
    /// workbooks may both hold a Module1.
    /// </summary>
    private DispatchObject? FindComponent(string component, string? projectId, out string? foundProject)
    {
        foundProject = null;

        using var projects = _editor.GetObject("VBProjects");
        var count = projects?.GetInt32("Count") ?? 0;

        for (var i = 1; i <= count; i++)
        {
            using var project = projects!.GetItem(i);

            if (project is null)
            {
                continue;
            }

            var identity = ProjectReader.Identity(project).Id;

            if (projectId is not null && !string.Equals(identity, projectId, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (ProjectReader.IsLocked(project))
            {
                continue;
            }

            using var components = project.GetObject("VBComponents");
            var matched = components?.FirstItemMatching(
                candidate => string.Equals(candidate.GetString("Name"), component, StringComparison.OrdinalIgnoreCase)
            );

            if (matched is not null)
            {
                foundProject = identity;
                return matched;
            }
        }

        return null;
    }

    /// <summary>
    /// Resolves which project owns <paramref name="component"/> when <paramref name="explicitProjectId"/>
    /// is omitted: prefers <see cref="_shownProject"/> when it holds a matching unlocked component,
    /// otherwise returns the unique unlocked project holding that component, or sets
    /// <paramref name="ambiguityError"/> when multiple non-shown projects match.
    /// </summary>
    private string? ResolveModuleTargetProject(string component, string? explicitProjectId, out string? ambiguityError)
    {
        ambiguityError = null;

        if (explicitProjectId is not null)
        {
            return explicitProjectId;
        }

        if (_shownProject is not null)
        {
            using var inShown = FindComponent(component, _shownProject, out var shownMatch);

            if (inShown is not null)
            {
                return shownMatch ?? _shownProject;
            }
        }

        var matches = new List<string>();
        using var projects = _editor.GetObject("VBProjects");
        var count = projects?.GetInt32("Count") ?? 0;

        for (var i = 1; i <= count; i++)
        {
            using var project = projects!.GetItem(i);

            if (project is null || ProjectReader.IsLocked(project))
            {
                continue;
            }

            using var components = project.GetObject("VBComponents");
            using var match = components?.FirstItemMatching(candidate =>
            {
                try
                {
                    return string.Equals(candidate.GetString("Name"), component, StringComparison.OrdinalIgnoreCase);
                }

                catch
                {
                    return false;
                }
            });

            if (match is not null)
            {
                matches.Add(ProjectReader.Identity(project).Id);
            }
        }

        if (matches.Count == 1)
        {
            return matches[0];
        }

        if (matches.Count > 1)
        {
            var names = matches
                .Select(id => DisplayFromProjectId(id) ?? id)
                .Distinct(StringComparer.OrdinalIgnoreCase);
            ambiguityError =
                $"'{component}' exists in multiple open projects ({string.Join(", ", names)}); pass project= to choose one.";
        }

        return null;
    }

    private DispatchObject? FindCodePane(string component, string? projectId = null)
    {
        // An explicit project wins; the shown project stands in when the name is the module on
        // the surface; anything else searches every project the way it always has.
        var owner = projectId ?? (IsShownComponent(component) ? _shownProject : null);

        using var found = FindComponent(component, owner, out _);
        using var module = found?.GetObject("CodeModule");

        // Reading CodePane on a module that has never been opened creates the pane, which is what
        // makes navigating to a module the user has not opened work at all.
        return module?.GetObject("CodePane");
    }

    /// <summary>True when this name is the module currently on the surface.</summary>
    private bool IsShownComponent(string component) =>
        string.Equals(component, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// The identity behind a workbook name the tree uses, or null when nothing matches. The
    /// tree names workbooks by file name, which is what FindProjectByDisplayName matches.
    /// </summary>
    private string? ProjectIdFromDisplay(string? display)
    {
        if (string.IsNullOrEmpty(display))
        {
            return null;
        }

        /*
         * THE NUMBERED NAME FIRST, because that is the name the surface was given.
         *
         * Two unsaved workbooks are both called "VBAProject", so the tree numbers them
         * "VBAProject 01" and "VBAProject 02" and that is what comes back on a click. No project
         * answers to those names, so the search below found nothing, the caller fell back to the
         * shown project, and clicking a module in either new workbook opened a module of
         * whichever workbook was already on screen (reported 2026-08-08, minutes after the
         * numbering went in and caused it).
         *
         * `_projectNames` is the map the tree was built from, id to the name it was shown under,
         * so reversing it answers exactly what the surface meant. Only then fall through to
         * matching a project's own name, which is what an unnumbered display is.
         */
        /*
         * AN IDENTITY IS ACCEPTED TOO, because this product hands them out and then would not
         * take them back.
         *
         * `projects` answers a `projectId` that is the workbook's full path, and `projectHolding`
         * on the client passes that straight to a caller - so the one route built to answer "which
         * workbook holds this module" produced an argument every route taking a `project` refused.
         * Refused SILENTLY: an unmatched name resolves to null, the caller falls back to whichever
         * workbook answers first, and with two workbooks each holding a Helpers the answer is the
         * wrong one. Measured 2026-08-11 with both fixtures open: `readModule("Helpers", twin.projectId)`
         * returned RenameFixture's copy, and `pane open` with the same argument opened the wrong
         * workbook's module and reported ran:true.
         *
         * That is the "a name is not an identity across workbooks" defect the two-workbook case
         * exists to catch, living in the identity plumbing itself. `project` (singular) confuses it
         * further by answering `projectId` as the DISPLAY name, which is why every suite works: they
         * all pass that one.
         */
        foreach (var id in _projectNames.Keys)
        {
            if (string.Equals(id, display, StringComparison.OrdinalIgnoreCase))
            {
                return id;
            }
        }

        foreach (var (id, shown) in _projectNames)
        {
            if (string.Equals(shown, display, StringComparison.OrdinalIgnoreCase))
            {
                return id;
            }
        }

        // Which understands a path and an identity as well as a shown name, so there is nothing
        // left to try here.
        using var project = FindProjectByDisplayName(display);
        return project is null ? null : ProjectReader.Identity(project).Id;
    }

    private long _lastPublishedSeedEdition;

    /// <summary>
    /// Sends each open document the squiggles that belong to it.
    ///
    /// Findings arrive for whole projects and the surface holds one model per open module
    /// (decision 12), so they are filtered per document. A document with none is sent an empty
    /// set rather than skipped: that is what clears squiggles the user has just fixed.
    ///
    /// The active-line hold call sites name the modules their hold change touched. A hold hides
    /// findings by module name, so beginning or releasing one can alter the markers of the held
    /// and released modules only - every other open document's set is provably identical to what
    /// it already shows, and re-sending those sets on every line the caret enters while typing
    /// was the audit's C12. No names means what it always meant: publish to every document.
    /// </summary>
    private bool PublishMarkersToSurface(params string?[] touchedModules)
    {
        var surface = _editorSurface;

        if (surface is null)
        {
            return false;
        }

        var targets = new List<(string Module, string? Project)>();

        foreach (var (module, project) in surface.OpenDocuments)
        {
            if (
                touchedModules.Length > 0
                && !touchedModules.Any(
                    touched => touched is not null && string.Equals(touched, module, StringComparison.OrdinalIgnoreCase)
                )
            )
            {
                continue;
            }

            targets.Add((module, project));
        }

        if (targets.Count == 0)
        {
            return false;
        }

        // Snapshot findings and attribute drift findings once per publish and index by module
        // so N open documents do not scan the entire findings set N times.
        var wantedModules = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var (module, _) in targets)
        {
            wantedModules.Add(module);
        }

        var byModule = new Dictionary<string, List<Finding>>(wantedModules.Count, StringComparer.OrdinalIgnoreCase);
        var findings = _findings;

        for (var i = 0; i < findings.Count; i++)
        {
            var finding = findings[i];

            if (!wantedModules.Contains(finding.Module))
            {
                continue;
            }

            if (!byModule.TryGetValue(finding.Module, out var bucket))
            {
                bucket = [];
                byModule[finding.Module] = bucket;
            }

            bucket.Add(finding);
        }

        // Include attribute annotations' drift squiggles too, so Problems entries have editor lightbulbs.
        foreach (var finding in AttributeFindings())
        {
            if (!wantedModules.Contains(finding.Module))
            {
                continue;
            }

            if (!byModule.TryGetValue(finding.Module, out var bucket))
            {
                bucket = [];
                byModule[finding.Module] = bucket;
            }

            bucket.Add(finding);
        }

        var anySent = false;

        foreach (var (module, project) in targets)
        {
            if (!byModule.TryGetValue(module, out var bucket))
            {
                anySent |= surface.ShowDiagnostics(module, project, []);
                continue;
            }

            var markers = new List<EditorMarker>(bucket.Count);

            for (var i = 0; i < bucket.Count; i++)
            {
                var f = bucket[i];

                if (
                    f.Project is not null
                    && project is not null
                    && !string.Equals(DisplayFromProjectId(f.Project), project, StringComparison.OrdinalIgnoreCase)
                )
                {
                    continue;
                }

                if (_activeLineHold.Hides(f.Module, f.StartLine, f.EndLine, project ?? DisplayFromProjectId(f.Project)))
                {
                    continue;
                }

                markers.Add(
                    new EditorMarker(
                        f.StartLine,
                        f.StartColumn,
                        f.EndLine,
                        f.EndColumn,
                        f.Severity,
                        f.Message,
                        f.Code,
                        f.Tag
                    )
                );
            }

            anySent |= surface.ShowDiagnostics(module, project, [.. markers]);
        }

        return anySent;
    }

    /// <summary>The editor's frame window, kept for placements recomputed outside window events.</summary>
    private nint _frame;

    /// <summary>The editor's document area, kept for the same reason.</summary>
    private nint _documentArea;
}
