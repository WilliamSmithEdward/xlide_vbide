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
    private string? WriteModule(
        string component,
        string text,
        string? ownerProject = null,
        bool hostRewrite = false,
        bool keepEveryCharacter = false,
        bool clearUnwritten = false,
        bool deferBatchRefresh = false
    ) =>
        WriteModule(
            component,
            text,
            out _,
            ownerProject,
            hostRewrite,
            keepEveryCharacter,
            clearUnwritten,
            deferBatchRefresh
        );

    private string? WriteModule(
        string component,
        string text,
        out ModuleWriteOutcome outcome,
        string? ownerProject = null,
        bool hostRewrite = false,
        bool keepEveryCharacter = false,
        bool clearUnwritten = false,
        bool deferBatchRefresh = false
    )
    {
        outcome = default;
        using var activityScope = HostActivity.Enter("write", component);

        try
        {
            // A write is normally about the module on the surface, so it goes to the shown
            // project's component - never to a same-named module in another workbook that
            // happened to enumerate first. A caller who knows better says so: the close
            // path reverts background tabs, whose owner is the tab's workbook, not the
            // shown one.
            var owner = ownerProject
                ?? (string.Equals(component, _editorSurface?.Module, StringComparison.OrdinalIgnoreCase)
                    ? _shownProject
                    : null);

            using var found = FindComponent(component, owner, out var foundOwner);
            using var module = found?.GetObject("CodeModule");

            if (found is null || module is null)
            {
                Log.Warn($"write: {component} has no code module");
                return $"{component} has no code module to write to";
            }

            // Read the owning project's execution mode fresh rather than trusting _inBreak or the
            // active project alone: running code cannot be edited, while a paused project accepts
            // VBE7 Edit-and-Continue line writes without losing its stack (#607).
            var mode = ProjectModeOf(foundOwner ?? owner);

            if (mode != DesignMode && mode != BreakMode)
            {
                return $"{component} was not written while the project is running. "
                    + "Break or Reset the run, then write again.";
            }

            // A LINE THE EDITOR CANNOT HOLD IS NOT WRITTEN AT ALL.
            //
            // It does not refuse one. It takes it and BREAKS it, at 1,023 characters, with no
            // continuation character: the statement is cut in half and a string literal is left
            // unterminated, so what lands is not code. Measured 2026-08-09 - 1,022 characters come
            // back identical, 1,023 come back as two lines, and a 2,018-character Debug.Print
            // became a 1,023-character fragment followed by a 995-character one.
            //
            // Refused here rather than repaired. A continuation would have to be inserted INSIDE
            // the developer's expression, and inside a string literal that means splitting it and
            // concatenating - a rewrite of their code to make it fit, decided by us. Better to say
            // which line and let them break it where it belongs.
            if (Core.Editor.ModuleText.FirstLineTooLong(text) is { } tooLong)
            {
                Log.Warn($"write: {component} line {tooLong.At} is {tooLong.Length} characters; nothing written");
                return $"{component} was not written: line {tooLong.At} is {tooLong.Length} characters. "
                    + $"The editor holds {Core.Editor.ModuleText.LongestLine} in a line and breaks "
                    + "anything longer in half without a continuation, which would not be valid "
                    + "code. Break the line yourself and it will write.";
            }

            // A MODULE PAST VBA'S LINE CEILING IS NOT WRITTEN AT ALL. The editor holds 65,534
            // lines in one module and does not refuse a 65,535th: an InsertLines that carried a
            // 64,803-line module to 65,803 faulted its C runtime and took Excel with it
            // (2026-09-09, PerfFixture). Nothing this product could do with the text would make
            // it fit, so the count is said and the module is left as it is.
            var lineCount = Core.Editor.LineDiff.CountLines(text);

            if (lineCount > Core.Editor.ModuleText.MostLines)
            {
                Log.Warn(
                    $"write: {component} would be {lineCount} lines, past the editor's {Core.Editor.ModuleText.MostLines}; nothing written"
                );
                return $"{component} was not written: {lineCount:N0} lines is past the "
                    + $"{Core.Editor.ModuleText.MostLines:N0} the editor holds in one module, and it faults rather "
                    + "than refuses. Split the module and it will write.";
            }

            // What the module holds before any of this, when a caller has said the write is all or
            // nothing. One read, on the import path only, which is already the slow one.
            var wasHoldingBefore = keepEveryCharacter ? ProjectReader.ReadSource(found) : null;

            // The baseline belongs to the workbook actually found: a line diff computed against
            // another workbook's same-named module would write a merge of the two.
            var foundDisplay = DisplayFromProjectId(foundOwner ?? owner);
            var writtenKey = WrittenKey(component, foundDisplay);

            // The changed lines alone, when we know where they are. Replacing a whole large
            // module makes the host reparse every line of it - seconds, on the thread the
            // keystrokes live on - where typing only ever touches a few. The whole replace below
            // remains for a rewrite too large to call an edit.
            //
            // NO BASELINE IS NOT A REASON TO REPLACE THE MODULE. It used to be: the baseline is
            // remembered from what this session has written or shown, so the FIRST write to a
            // module nobody has opened had none and replaced all of it. That is not a rare path -
            // it is a rename reaching modules that are not open, an import, a replace-all, any
            // api write - and on a 64,802-line module it takes Excel off the air long enough for
            // Windows to mark the window Not Responding (caught doing exactly that at 05:17 on
            // 2026-08-21, "took 0ms to compare and is replacing the module").
            //
            // So the module is asked what it holds instead: one read, about 40ms at that size,
            // against seconds of reparse. The import path has already read it for its
            // all-or-nothing check, and that copy is used rather than read again.
            string? known = null;
            var remembered = mode != BreakMode && _writtenModules.TryGetValue(writtenKey, out known);
            var baseline = mode == BreakMode
                ? ProjectReader.ReadSource(found)
                : remembered ? known : wasHoldingBefore ?? ProjectReader.ReadSource(found);

            // THE REMEMBERED BASELINE IS A BELIEF, and a line diff writes into the module by line
            // number on the strength of it. Something else that adds or removes lines - a macro or
            // another add-in writing code, the object model from the Immediate window - moves
            // every number below it, and the diff then overwrote the wrong lines: the module kept
            // a stale copy of a line beside the new one and lost its last line (found 2026-10-13
            // hunting #105). A line count that disagrees costs one read to get the truth.
            if (
                remembered
                && baseline is not null
                && known is not null
                && module.GetInt32("CountOfLines") is var holding
                && holding != LineCount(baseline)
            )
            {
                Log.Warn(
                    $"write: {component} holds {holding} line(s) where {LineCount(baseline)} were last written; reading it before the diff"
                );
                baseline = ProjectReader.ReadSource(found);
            }

            if (!hostRewrite && baseline is not null)
            {
                SeedSavedBaselineIfAbsent(foundDisplay, component, baseline);
            }

            // Declared out here because the call below is short-circuited: with no baseline there
            // is no diff to attempt and no window to hear about.
            IReadOnlyList<LineWindow>? windows = null;

            // How many lines the module held when it was replaced whole, for the breakpoint
            // record: a replacement deletes every line, and the editor's breakpoints with them.
            int? replacedWhole = null;

            // TIMED, because this is the host thread and the numbers were guesses until they were
            // not. The two halves answer different questions: `found` is ours - comparing the
            // texts and deciding what to write - and `took` is the editor's, taking it. A write
            // that is slow in the first is a bug here; one slow in the second is what the editor
            // charges for the module's size.
            IReadOnlyList<Core.Editor.LineDiff>? breakChanges = null;
            var breakNoChange = false;

            if (mode == BreakMode)
            {
                if (baseline is null)
                {
                    Log.Warn($"write: {component} not written - could not read native baseline while stopped");
                    return $"{component} was not written while stopped: this edit may reset the debugger. "
                        + "Keep debugging with the edit held in XLIDE, or Reset and apply it.";
                }

                var breakPlan = Core.Editor.BreakModeEditPlan.Plan(baseline, text);

                if (breakPlan.Kind == Core.Editor.BreakModeEditKind.RequiresReset)
                {
                    Log.Warn($"write: {component} not written - break-mode change requires reset ({breakPlan.Reason})");
                    return $"{component} was not written while stopped: this edit may reset the debugger. "
                        + "Keep debugging with the edit held in XLIDE, or Reset and apply it.";
                }

                if (breakPlan.Kind == Core.Editor.BreakModeEditKind.NoChange)
                {
                    breakNoChange = true;
                }

                else
                {
                    breakChanges = breakPlan.Changes;
                }
            }

            var diffing = System.Diagnostics.Stopwatch.StartNew();
            bool wroteDiff;

            if (mode == BreakMode)
            {
                if (breakNoChange)
                {
                    wroteDiff = true;
                    windows = [];
                }

                else
                {
                    var activeStopLine = _inBreak
                        && _breakStop.TrueStop is { } breakStop
                        && breakStop.MatchesModule(foundOwner ?? owner, component)
                        ? breakStop.Line
                        : (int?)null;

                    using var decliner = DialogWatch.DecliningConfirmations();

                    try
                    {
                        wroteDiff = TryWriteBreakModeLines(
                            module,
                            breakChanges!,
                            activeStopLine,
                            decliner,
                            out windows
                        );

                        if (decliner.Declined)
                        {
                            RollbackBreakModeLines(module, breakChanges!, failedIndex: -1, deletedCurrent: false);
                            Log.Warn($"write: {component} break-mode edit prompted VBE reset and was declined");
                            return $"{component} was not written while stopped: this edit may reset the debugger. "
                                + "Keep debugging with the edit held in XLIDE, or Reset and apply it.";
                        }
                    }

                    catch (Exception breakWriteEx)
                    {
                        Log.Warn(
                            $"write: {component} break-mode edit refused by VBE ({breakWriteEx.GetType().Name}: {breakWriteEx.Message})"
                        );
                        return $"{component} was not written while stopped: this edit may reset the debugger. "
                            + "Keep debugging with the edit held in XLIDE, or Reset and apply it.";
                    }
                }
            }

            else
            {
                wroteDiff = baseline is not null && TryWriteLineDiff(module, baseline, text, out windows);
            }

            diffing.Stop();

            if (!wroteDiff)
            {
                // WHAT THE MODULE HOLDS NOW, BEFORE ANY OF IT IS DELETED.
                //
                // The copy costs a read of the same text the write reads back anyway, and it is the
                // only thing standing between a refused write and a developer's lost work. Measured
                // against the write it protects: 3ms of a 1,037ms write at 1,002 lines, 66ms of a
                // 12,594ms write at 40,002. Half a percent, at the size where losing it hurts most.
                //
                // Only on this path. The diff path already knows the lines it is about to remove
                // and puts them back itself, so it pays nothing.
                //
                // And the import path has already read it, at the top, for the all-or-nothing
                // check - the same component, with nothing written in between, so the second read
                // could only ever return the same text. Import is the slow path and this is the
                // largest single read in it.
                var wasHolding = wasHoldingBefore ?? ProjectReader.ReadSource(found);

                var existing = module.GetInt32("CountOfLines");
                replacedWhole = existing;

                if (existing > 0)
                {
                    module.Invoke("DeleteLines", 1, existing);
                }

                // A module with nothing in it is a legitimate state, and asking the host to add
                // an empty string to one is not.
                if (text.Length > 0)
                {
                    try
                    {
                        FillEmptyModule(module, text);
                    }

                    catch (Exception refusal)
                    {
                        var restored = PutModuleBack(module, wasHolding);
                        Log.Error(
                            $"write: {component} was refused{(restored ? " and its previous text was put back" : string.Empty)}",
                            refusal
                        );

                        // The words the editor used, which name the real limit. "Out of memory" is
                        // what it says about a module past its identifier budget, and that is far
                        // more useful to a developer than anything this could invent.
                        return restored
                            ? $"{component} was not written: {refusal.Message}. What it held before is back."
                            : $"{component} was not written: {refusal.Message}. Its previous text could NOT be restored.";
                    }
                }
            }

            var reconciledOwner = foundOwner ?? owner;

            // READ BACK ONLY WHAT WAS WRITTEN, when what was written can be checked on its own.
            //
            // The read below is the editor's own copy, and it is here because the editor rewrites
            // what it is given (see the comment under it). A whole-module read to check a
            // one-line edit costs the same as reading the module: on a 64,802-line module a write
            // of identical text - which touches the editor not at all - still cost about 100ms of
            // host thread, most of it this read and the comparison after it, on every pause in
            // typing (measured 2026-08-21).
            //
            // So: nothing written means nothing to check. A window written means the window is
            // read back and compared against exactly what went in, with the module's line count
            // as the guard - if the editor inserted or removed a line anywhere, or changed one
            // outside the window, the count moves and the whole module is read as before. Any
            // mismatch at all falls back to the full read, so the checks below see the same text
            // they always did.
            var checkedWindow = wroteDiff
                && (windows is null || windows.Count == 0 || WindowsCameBackIntact(module, windows));

            // Read straight back and remembered, but not pushed into the surface.
            //
            // The editor rewrites what it is given, and its rewrites are the kind a developer is in
            // the middle of doing for themselves: it completes the parentheses on a procedure and
            // inserts a blank body for one. Sending that back mid-keystroke duplicated what had
            // just been typed and inserted lines nobody asked for. What it holds is remembered as
            // the baseline instead, so a later comparison sees changes made by something else and
            // not the editor's own tidying of our own write.
            var stored = checkedWindow ? text : ProjectReader.ReadSource(found);

            // A CHARACTER THE HOST CONVERTED RATHER THAN STORED.
            //
            // Nothing failed: the write was accepted and Excel quietly substituted, because module
            // text lives in the system ANSI code page. On import that is the developer's file about
            // to be lost, so the module goes back to what it held and the row is reported failed.
            // On every other path it is said once and allowed, for the reasons on the parameter.
            // Skipped when the read-back above already proved the module holds exactly this text:
            // a comparison of a string with itself can only answer "nothing was lost", and on a
            // 1.49MB module it walks both copies to say so.
            if (
                !ReferenceEquals(text, stored)
                && Core.Editor.ModuleText.FirstCharacterLost(text, stored ?? string.Empty) is { } lost
            )
            {
                var said = $"{component}: this machine's VBA cannot store {lost.Describe()}, on line "
                    + $"{lost.Line}. {Engine.HostApp.DisplayName} converts it on the way in, so the module would not hold "
                    + "what was written.";

                if (keepEveryCharacter)
                {
                    var restored = PutModuleBack(module, wasHoldingBefore);
                    Log.Warn(
                        $"write: {said} Nothing was written"
                            + (restored ? " and the module is as it was." : "; the module could NOT be put back.")
                    );

                    return restored
                        ? $"{said} Nothing was written and the file on disk is untouched."
                        : $"{said} Nothing was written, and the module could NOT be put back.";
                }

                // Once per module, not once per pause in typing. The surface goes on holding the
                // character we cannot store, so every later write-back finds the same loss, and
                // the tenth copy of the sentence is in the way of the work. Kept apart from the
                // refusal notices because this one is not cleared by the write succeeding: the
                // write DID succeed, and saying it again next time would be the same repetition.
                if (!_saidAboutConversion.TryGetValue(writtenKey, out var already) || already != said)
                {
                    _saidAboutConversion[writtenKey] = said;
                    Log.Warn($"write: {said} It was written anyway; this path has nowhere else to keep it.");
                    _editorSurface?.Notify(said);
                }
            }

            // Reconcile breakpoints only after the write is committed (after any keepEveryCharacter rollback).
            ReconcileBreakpointsAfterWrite(
                component,
                DisplayFromProjectId(reconciledOwner),
                reconciledOwner,
                replacedWhole is { } held
                    ? [new Core.Editor.Breakpoints.WrittenWindow(1, held, 0, InPlace: false)]
                    : windows is null ? [] : [.. windows.Select(window => window.Written)],
                text
            );

            // WHAT THIS WRITE DID, for the change log. The texts are both already in hand - the
            // baseline is what the diff was computed against and `stored` is what the module holds
            // now - so recording costs a hash and, the first time a round touches a module, one
            // copy. Nothing is read, nothing is written to the workbook, and a log that cannot
            // keep up never fails the write: see RecordChange.
            RecordChange(
                component,
                foundOwner ?? owner,
                Core.Changes.ChangeKind.Written,
                baseline,
                stored ?? text,
                componentKind: ComponentKind(found.GetInt32("Type"))
            );

            var committedNative = stored ?? text;
            var committedDisplay = DisplayFromProjectId(foundOwner ?? owner);
            _writtenModules[writtenKey] = committedNative;
            _breakNativeBaselines.Remove(writtenKey);
            _editorSurface?.NoteNativeBaseline(component, committedDisplay, committedNative);
            InvalidateWorkbookSavedCache(committedDisplay);

            // WHAT THE VBE MADE OF IT, SHOWN AS IT SHOWS IT. The native editor respaces a line,
            // closes a string and writes `1.0` as `1#` the moment the line is left; the page kept
            // the text as typed until the module was shown again, so it read differently from the
            // code that compiles (2026-10-13). The surface sends those lines, and the page takes
            // them where nothing has been typed since.
            if (!hostRewrite && stored is not null && !string.Equals(stored, text, StringComparison.Ordinal))
            {
                _editorSurface?.AdoptLines(component, committedDisplay, text, stored);
            }

            if (hostRewrite)
            {
                // The engine's live copy of a module OUTRANKS its seeded copy everywhere -
                // search, completion, diagnosis - which is what keeps answers exact
                // mid-keystroke, and the typing path maintains it by streaming edits ahead of
                // the write. A host rewrite bypasses the page, so the live copy is corrected
                // here, or the engine keeps diagnosing text that no longer exists - the
                // problems of a discarded edit survived the close and the reopen (2026-08-05).
                //
                // Unless the surface mirrors the module: then the Sync below tells the engine, in
                // order with the typing, and telling it here as well would send a large module twice.
                if (_editorSurface?.Mirrors(component, DisplayFromProjectId(foundOwner ?? owner)) != true)
                {
                    _analysis?.NotifyLiveText(component, stored ?? text, null, foundOwner ?? owner);
                }

                // AND THE SURFACE, which this used to leave behind entirely.
                //
                // "A host rewrite bypasses the page" was the reason given for correcting the
                // engine here, and the page was then never corrected at all: a module written
                // from outside while its pane is open kept whatever text the surface last had.
                // Found 2026-08-08 with a freshly built fixture - the workbook held 42 lines,
                // the native pane held them too, and the editor showed an EMPTY document, so
                // every breakpoint on it was refused as "not an executable statement" because
                // the line being asked about did not exist on the surface.
                //
                // Sync only touches a document the surface actually holds, and leaves one whose
                // break-mode write was refused alone. It does replace a document with unwritten
                // edits, so a host rewrite flushes first. An edit still on its way from the page
                // is stamped with the text it was made against, and the surface drops it once
                // this sync has replaced that text (#105), rather than apply it to the new one.
                var synced = _editorSurface?.Sync(
                    component,
                    DisplayFromProjectId(foundOwner ?? owner),
                    stored ?? text,
                    clearUnwritten: clearUnwritten
                )
                    == true;

                var resolvedProjectId = foundOwner ?? owner;
                var roundNumber = ChangeLogFor(resolvedProjectId)?.RoundCount is > 0 and var count ? (int?)count : null;
                outcome = new ModuleWriteOutcome(
                    resolvedProjectId,
                    DisplayFromProjectId(resolvedProjectId),
                    roundNumber,
                    synced
                );

                // AND THE FOLDER, from the same text (#23). Typing moves a module on the typing
                // pause, from text that may not have reached the host yet; a rewrite that puts
                // the host's own text back then finds nothing to write, so no pass follows and
                // nothing else would read the annotation again - the tree kept the typed folder
                // over a document that no longer carried it (2026-09-05).
                NoteTypedFolder(foundOwner ?? owner, component, stored ?? text);
            }

            else
            {
                var resolvedProjectId = foundOwner ?? owner;
                var roundNumber = ChangeLogFor(resolvedProjectId)?.RoundCount is > 0 and var count ? (int?)count : null;
                outcome = new ModuleWriteOutcome(
                    resolvedProjectId,
                    DisplayFromProjectId(resolvedProjectId),
                    roundNumber,
                    false
                );
            }

            NoteTypedTags(foundOwner ?? owner, component, stored ?? text);

            // Writing to a VBE CodeModule moves VBE7's native ActiveCodePane caret to the end of
            // the written range as a side effect. Cancel any active host-caret follow window and
            // refresh the baseline so a trailing follow poll never mistakes our own write for a
            // host-initiated navigation.
            _hostCaretFollow.CancelFollow();
            RecordHostCaretBaselineFromActivePane();

            Log.Verbose(
                $"write: {component} took {diffing.ElapsedMilliseconds}ms to compare"
                    + (windows is { Count: 1 } touched
                        ? $" and wrote {touched[0].Count} line(s) at {touched[0].At} of {touched[0].TotalLines}"
                        : windows is { Count: > 1 } several
                            ? $" and wrote {several.Sum(one => one.Count)} line(s) in {several.Count} windows at "
                                + $"{string.Join(", ", several.Select(one => one.At))} of {several[0].TotalLines}"
                            : wroteDiff ? " and had nothing to write" : " and is replacing the module")
            );

            Log.Info(
                $"write: {component}, {text.Length} character(s){(wroteDiff ? " as a line diff" : string.Empty)}"
                    + (stored is not null && stored != text ? " (the editor reformatted it)" : string.Empty)
                    + (hostRewrite ? " (host rewrite; the engine's live copy follows)" : string.Empty)
            );

            if (!deferBatchRefresh)
            {
                // The write just made the workbook dirty; the tab dots follow. The page skips the
                // rebuild when nothing it draws has changed, so a write that changed no flag is free.
                PublishModules();

                // The full pass re-reads every module, reseeds the engine, and diagnoses the whole
                // project - work worth doing, but not per pause: the live pass keeps the shown
                // module honest between full passes, and a full pass running is what a completion
                // queues behind. It runs when the write was structural, or when its turn has come.
                // A host rewrite never waits its turn: the developer just watched the text change,
                // and the Problems pane must follow it now, not a quiet-period later.
                var now = Environment.TickCount64;

                if (hostRewrite || !wroteDiff || now - _lastFullAnalysis > FullAnalysisQuietMilliseconds)
                {
                    _lastFullAnalysis = now;
                    _fullAnalysisDeferred = false;
                    _analysis?.Reanalyse();
                }

                else
                {
                    _fullAnalysisDeferred = true;
                }
            }

            else
            {
                _fullAnalysisDeferred = true;
            }

            return null;
        }

        catch (Exception ex)
        {
            Log.Error($"write: {component} could not be updated", ex);
            return $"{component} could not be written: {ex.Message}";
        }
    }

    /// <summary>
    /// Puts a text into an EMPTY module, and only that text.
    ///
    /// NOT AddFromString, WHICH CORRUPTS SOME MODULES. Hand it a module holding a `Declare`
    /// broken over a line continuation and the editor appends a line reading `()` to the end of
    /// the module - not a rewrite of the statement, a new line of nonsense at the bottom, which
    /// does not compile. Reproduced on 2026-08-21 outside this product entirely, in a throwaway
    /// workbook with no add-in loaded:
    ///
    ///   Private Declare PtrSafe Function utc_popen Lib "/usr/lib/libc.dylib" Alias "popen" _
    ///       (ByVal utc_Command As String, ByVal utc_Mode As String) As LongPtr
    ///
    ///   AddFromString: 1,124 lines in, 1,125 back, every line identical plus a trailing `()`
    ///   InsertLines:   1,124 lines in, 1,125 back, every line identical plus a trailing blank
    ///
    /// Put the same declaration on one line and AddFromString is clean, which is why it took a
    /// real module to find: it is the continuation the editor mishandles. It cost the owner a
    /// module that would not compile, pasted from a file that was fine (VBA-JSON, whose Mac
    /// branch declares four of these).
    ///
    /// So the lines go in through InsertLines, which reproduces the text exactly, and the blank
    /// line it leaves after them is removed. Anything past the line count that was handed over
    /// was added by the editor, and none of it was asked for.
    /// </summary>
    private static void FillEmptyModule(DispatchObject module, string text)
    {
        module.Invoke("InsertLines", 1, text);

        var wanted = Core.Editor.LineDiff.CountLines(text);
        var present = module.GetInt32("CountOfLines");

        if (present > wanted)
        {
            var extra = present - wanted;
            var trailing = module.GetStringIndexed("Lines", wanted + 1, extra);

            if (trailing is not null && string.IsNullOrWhiteSpace(trailing))
            {
                module.Invoke("DeleteLines", wanted + 1, extra);
            }
        }
    }

    /// <summary>
    /// Puts a module's previous text back after a write the editor refused.
    ///
    /// True when the module is holding it again. False is the case that matters: the developer's
    /// text is gone and nothing here can bring it back, so the caller says so in those words rather
    /// than reporting a tidy failure. It happens - a module pushed past the editor's identifier
    /// budget leaves the whole VBE unable to take anything, including what it had a moment ago,
    /// and it stays that way until Excel is restarted (measured 2026-08-09).
    /// </summary>
    private static bool PutModuleBack(DispatchObject module, string? previous)
    {
        try
        {
            var present = module.GetInt32("CountOfLines");

            if (present > 0)
            {
                module.Invoke("DeleteLines", 1, present);
            }

            if (!string.IsNullOrEmpty(previous))
            {
                FillEmptyModule(module, previous);
            }

            return true;
        }

        catch (Exception ex)
        {
            Log.Error("write: the module's previous text could not be put back", ex);
            return false;
        }
    }

    private void FinishDeferredBatchRefresh()
    {
        PublishModules();
        _lastFullAnalysis = Environment.TickCount64;
        _fullAnalysisDeferred = false;
        _analysis?.Reanalyse();
    }

    /// <summary>
    /// What a diff write put into the module: where it started, how many lines it inserted, how
    /// many the module should hold afterwards, and the exact text of the window. Enough to check
    /// the write by reading back THAT WINDOW rather than the whole module - see the read-back in
    /// <see cref="WriteModule"/>. Null when nothing was written at all.
    ///
    /// And where the window stood BEFORE the write - <paramref name="BaselineAt"/>, the
    /// <paramref name="Removing"/> lines it replaced, and whether it replaced them
    /// <paramref name="InPlace"/> - which is what the breakpoint record follows afterwards.
    /// </summary>
    private sealed record LineWindow(
        int At,
        int Count,
        int TotalLines,
        string Text,
        int BaselineAt,
        int Removing,
        bool InPlace
    )
    {
        public Core.Editor.Breakpoints.WrittenWindow Written => new(BaselineAt, Removing, Count, InPlace);
    }

    /// <summary>
    /// The most lines a window may hold and still be written line for line. Past this a paste is
    /// a rewrite, and one deletion and one insertion are what the editor takes fastest.
    /// </summary>
    private const int InPlaceMostLines = 256;

    /// <summary>
    /// Replaces a window's lines one for one, which is the edit the editor takes without a reset,
    /// and which says exactly which lines still exist afterwards - the ones whose breakpoints the
    /// write-back then puts back, since the editor forgets a breakpoint on every line a write
    /// touches, this call included (#84, measured 2026-10-08). A refusal part way puts the lines
    /// already replaced back the same way.
    /// </summary>
    private static void ReplaceLines(DispatchObject module, int at, string text, string removed)
    {
        var lines = text.Split("\r\n", StringSplitOptions.None);
        var before = removed.Split("\r\n", StringSplitOptions.None);

        for (var i = 0; i < lines.Length; i++)
        {
            try
            {
                module.Invoke("ReplaceLine", at + i, lines[i]);
            }

            catch
            {
                for (var back = i - 1; back >= 0 && back < before.Length; back--)
                {
                    try
                    {
                        module.Invoke("ReplaceLine", at + back, before[back]);
                    }

                    catch (Exception putBack)
                    {
                        Log.Error("write: a replaced line could not be put back", putBack);
                    }
                }

                throw;
            }
        }
    }

    /// <summary>Cached native baselines per module while edits are deferred in Break Mode (#607).</summary>
    private readonly Dictionary<string, string> _breakNativeBaselines = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Snapshot texts that statically classified as Safe but were declined at runtime by VBE7
    /// (for example an edit on an active caller call-site line), keyed by <see cref="WrittenKey"/> (#607).
    /// </summary>
    private readonly Dictionary<string, string> _runtimeResetRequired = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Single-entry reference cache for stop-line mapping on steady 150ms debug polls.</summary>
    private (
        string? ProjectId,
        string Module,
        int NativeLine,
        string DeferredText,
        int MappedLine
    )? _breakStopLineMapCache;

    /// <summary>Clears cached break-mode baseline snapshots and stop-line map entries.</summary>
    private void ClearBreakEditCaches()
    {
        _breakNativeBaselines.Clear();
        _runtimeResetRequired.Clear();
        _breakStopLineMapCache = null;
        ClearBreakHoverCache();
    }

    /// <summary>
    /// Maps a native Break Mode stop line through a module's deferred surface edits so the yellow
    /// current-statement arrow tracks line insertions/deletions above the stop without COM polling.
    /// </summary>
    private int MapDeferredBreakStopLine(string? projectId, string module, int nativeLine, string deferredText)
    {
        if (
            _breakStopLineMapCache is { } cached
            && cached.NativeLine == nativeLine
            && ReferenceEquals(cached.DeferredText, deferredText)
            && string.Equals(cached.Module, module, StringComparison.OrdinalIgnoreCase)
            && string.Equals(cached.ProjectId, projectId, StringComparison.OrdinalIgnoreCase)
        )
        {
            return cached.MappedLine;
        }

        var key = WrittenKey(module, DisplayFromProjectId(projectId));

        if (!_breakNativeBaselines.TryGetValue(key, out var baseline))
        {
            baseline = _editorSurface?.NativeBaselineOf(module, DisplayFromProjectId(projectId));

            if (baseline is null)
            {
                try
                {
                    using var found = FindComponent(module, projectId, out _);
                    baseline = found is null ? null : ProjectReader.ReadSource(found);
                }

                catch
                {
                    baseline = null;
                }
            }

            if (baseline is null)
            {
                return nativeLine;
            }

            _breakNativeBaselines[key] = baseline;
        }

        var mapped = Core.Editor.BreakModeEditPlan.MapLine(baseline, deferredText, nativeLine);
        _breakStopLineMapCache = (projectId, module, nativeLine, deferredText, mapped);
        return mapped;
    }

    /// <summary>
    /// Atomically validates and commits all pending/deferred edits while paused in Break Mode (#607).
    /// Returns true if every edited module either had no net diff or applied cleanly via VBE7
    /// Edit-and-Continue without resetting; returns false (touching zero native modules, rolling back
    /// any earlier module if VBE7 declines a later one) and names the first blocking module and
    /// canonical Reset reason code if Reset is genuinely required.
    /// </summary>
    private bool TryCommitDeferredBreakEdits(out string? blockingModule, out string? blockingProject) =>
        TryCommitDeferredBreakEdits(out blockingModule, out blockingProject, out _);

    private bool TryCommitDeferredBreakEdits(
        out string? blockingModule,
        out string? blockingProject,
        out string? blockingReason
    )
    {
        blockingModule = null;
        blockingProject = null;
        blockingReason = null;

        var surface = _editorSurface;

        if (surface is null)
        {
            return true;
        }

        var pending = surface.PendingDocuments();

        if (pending.Count == 0)
        {
            return true;
        }

        return TryCommitDeferredBreakBatch(pending, out blockingModule, out blockingProject, out blockingReason);
    }

    /// <summary>
    /// Silently attempts Edit-and-Continue commit for a single module (for example before toggling a
    /// breakpoint or evaluating in Immediate during Break Mode) without prompting a Reset modal.
    /// </summary>
    private bool TryCommitDeferredBreakEditsForModule(string targetModule, string? targetProject)
    {
        var surface = _editorSurface;

        if (surface is null || !surface.TryGetPendingDocText(targetModule, targetProject, out var pendingText))
        {
            return true;
        }

        return TryCommitDeferredBreakBatch([(targetModule, targetProject, pendingText)], out _, out _, out _);
    }

    private sealed record PlannedBreakCommit(
        string Module,
        string? ProjectDisplay,
        string? ProjectId,
        string Text,
        string Baseline,
        bool IsBreakMode,
        bool IsNoChange,
        IReadOnlyList<Core.Editor.LineDiff> BreakChanges
    );

    private bool TryCommitDeferredBreakBatch(
        IReadOnlyList<(string Module, string? Project, string Text)> pending,
        out string? blockingModule,
        out string? blockingProject,
        out string? blockingReason
    )
    {
        blockingModule = null;
        blockingProject = null;
        blockingReason = null;

        var surface = _editorSurface;

        if (surface is null || pending.Count == 0)
        {
            return true;
        }

        var batch = new List<PlannedBreakCommit>(pending.Count);

        // Phase 1: Validate EVERY pending document before writing ANY native module.
        foreach (var (moduleName, projectDisplay, text) in pending)
        {
            var projectId = ProjectIdFromDisplay(projectDisplay);
            using var found = FindComponent(moduleName, projectId, out var foundOwner);

            if (found is null)
            {
                continue;
            }

            var resolvedOwner = foundOwner ?? projectId;
            var modMode = ProjectModeOf(resolvedOwner);

            if (modMode == RunMode)
            {
                blockingModule = moduleName;
                blockingProject = projectDisplay;
                blockingReason = "general";
                return false;
            }

            var baseline = ProjectReader.ReadSource(found);

            if (baseline is null)
            {
                blockingModule = moduleName;
                blockingProject = projectDisplay;
                blockingReason = "general";
                return false;
            }

            if (modMode != BreakMode)
            {
                batch.Add(
                    new PlannedBreakCommit(
                        moduleName,
                        projectDisplay,
                        resolvedOwner,
                        text,
                        baseline,
                        IsBreakMode: false,
                        IsNoChange: string.Equals(baseline, text, StringComparison.Ordinal),
                        BreakChanges: []
                    )
                );
                continue;
            }

            if (
                Core.Editor.ModuleText.FirstLineTooLong(text) is not null
                    || Core.Editor.LineDiff.CountLines(text) > Core.Editor.ModuleText.MostLines
            )
            {
                blockingModule = moduleName;
                blockingProject = projectDisplay;
                blockingReason = "largeRewrite";
                return false;
            }

            var plan = Core.Editor.BreakModeEditPlan.Plan(baseline, text);

            if (plan.Kind == Core.Editor.BreakModeEditKind.RequiresReset)
            {
                Log.Info($"break commit: {moduleName} requires Reset ({plan.Reason})");
                blockingModule = moduleName;
                blockingProject = projectDisplay;
                blockingReason = Core.Editor.BreakModeEditPlan.ReasonCode(plan.Reason);
                return false;
            }

            batch.Add(
                new PlannedBreakCommit(
                    moduleName,
                    projectDisplay,
                    resolvedOwner,
                    text,
                    baseline,
                    IsBreakMode: true,
                    IsNoChange: plan.Kind == Core.Editor.BreakModeEditKind.NoChange,
                    BreakChanges: plan.Changes
                )
            );
        }

        // Phase 2: Apply all validated edits; roll back earlier break-mode modules if VBE7 refuses a later one.
        _ghostReaders?.CancelInFlight();
        var appliedBreak = new List<PlannedBreakCommit>(batch.Count);

        foreach (var item in batch)
        {
            var itemKey = WrittenKey(item.Module, item.ProjectDisplay);

            if (item.IsNoChange)
            {
                _runtimeResetRequired.Remove(itemKey);
                surface.ClearCommittedPending(item.Module, item.ProjectDisplay, item.Text, item.Baseline);
                _saidAboutWrite.Remove(itemKey);
                continue;
            }

            var refused = WriteModule(item.Module, item.Text, item.ProjectId);

            if (refused is not null)
            {
                // Roll back any earlier break-mode modules written in this batch so native VBE
                // remains untouched and consistent with XLIDE's retained deferred edits.
                using var decliner = DialogWatch.DecliningConfirmations();

                for (var r = appliedBreak.Count - 1; r >= 0; r--)
                {
                    var prev = appliedBreak[r];

                    try
                    {
                        using var comp = FindComponent(prev.Module, prev.ProjectId, out _);
                        using var codeMod = comp?.GetObject("CodeModule");

                        if (codeMod is not null)
                        {
                            RollbackBreakModeLines(codeMod, prev.BreakChanges, failedIndex: -1, deletedCurrent: false);
                            var prevKey = WrittenKey(prev.Module, prev.ProjectDisplay);
                            _writtenModules[prevKey] = prev.Baseline;
                            _breakNativeBaselines[prevKey] = prev.Baseline;
                            surface.NoteNativeBaseline(prev.Module, prev.ProjectDisplay, prev.Baseline);
                        }
                    }

                    catch (Exception rollbackEx)
                    {
                        Log.Error($"break commit: could not roll back {prev.Module}", rollbackEx);
                    }

                    surface.MarkDeferredBreak(prev.Module, prev.ProjectDisplay);
                }

                surface.MarkDeferredBreak(item.Module, item.ProjectDisplay);
                _runtimeResetRequired[itemKey] = item.Text;
                blockingModule = item.Module;
                blockingProject = item.ProjectDisplay;
                blockingReason = "activeCallSite";
                RefreshBreakDebugStatus();
                return false;
            }

            _runtimeResetRequired.Remove(itemKey);
            surface.ClearCommittedPending(item.Module, item.ProjectDisplay, item.Text);
            _saidAboutWrite.Remove(itemKey);

            if (item.IsBreakMode)
            {
                appliedBreak.Add(item);
            }
        }

        ClearBreakEditCaches();

        if (appliedBreak.Count > 0)
        {
            _ghostReaders?.InvalidateTail();
            RefreshBreakStopAfterCommit(appliedBreak);
        }

        RefreshBreakDebugStatus();
        return true;
    }

    /// <summary>
    /// Updates <see cref="_breakStop"/> and <see cref="_lastStopFollowed"/> after break-mode edits
    /// shift the native stop line inside VBE7 so the yellow marker and subsequent polls stay aligned.
    /// </summary>
    private void RefreshBreakStopAfterCommit(IReadOnlyList<PlannedBreakCommit> appliedBreak)
    {
        if (_breakStop.TrueStop is not { } currentStop)
        {
            return;
        }

        foreach (var item in appliedBreak)
        {
            AdjustCallStackNativeLinesAfterCommit(item.ProjectDisplay, item.Module, item.Baseline, item.Text);

            if (!currentStop.MatchesModule(item.ProjectId, item.Module))
            {
                continue;
            }

            var shiftedLine = Core.Editor.BreakModeEditPlan.MapLine(item.Baseline, item.Text, currentStop.Line);

            // If ReconcileBreakpointsAfterWrite just moved ActiveCodePane to restore a breakpoint,
            // _selectionToPutBack holds VBE7's true post-write stop line (reading ActiveCodePane
            // directly would read the restored breakpoint's line and corrupt TrueStop, #607).
            if (
                _selectionToPutBack is { } savedSelection
                && string.Equals(savedSelection.Component, currentStop.Module, StringComparison.OrdinalIgnoreCase)
            )
            {
                shiftedLine = savedSelection.StartLine;
            }

            else
            {
                // Prefer VBE7's live ActiveCodePane selection if it is still focused on the stopped module
                // (for example when replacing the Stop line itself caused VBE7 to advance by one line).
                try
                {
                    using var pane = _editor.GetObject("ActiveCodePane");
                    using var codeMod = pane?.GetObject("CodeModule");
                    using var comp = codeMod?.GetObject("Parent");
                    var activeName = comp?.GetString("Name");

                    if (
                        pane is not null
                            && string.Equals(activeName, currentStop.Module, StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        Span<int> sel = stackalloc int[4];
                        pane.InvokeInt32s("GetSelection", sel);

                        if (sel[0] >= 1 && Core.Editor.BreakModeEditPlan.IsExecutableLine(item.Text, sel[0]))
                        {
                            shiftedLine = sel[0];
                        }
                    }
                }

                catch
                {
                    // Fall back to the deterministic diff-mapped line.
                }
            }

            _breakStop.AdjustTrueStopLine(item.ProjectId, item.Module, shiftedLine);

            if (
                _lastStopFollowed is { } followed
                && string.Equals(followed.Module, item.Module, StringComparison.OrdinalIgnoreCase)
                && (followed.ProjectId is null
                    || item.ProjectId is null
                    || string.Equals(followed.ProjectId, item.ProjectId, StringComparison.OrdinalIgnoreCase))
            )
            {
                _lastStopFollowed = (followed.ProjectId, followed.Module, shiftedLine);
            }

            if (
                string.Equals(_editorSurface?.Module, item.Module, StringComparison.OrdinalIgnoreCase)
                && (_editorSurface?.Project is null
                    || item.ProjectDisplay is null
                    || string.Equals(_editorSurface.Project, item.ProjectDisplay, StringComparison.OrdinalIgnoreCase))
            )
            {
                _editorSurface?.ShowCurrentLine(shiftedLine);
            }

            break;
        }
    }

    private static bool TryWriteBreakModeLines(
        DispatchObject module,
        IReadOnlyList<Core.Editor.LineDiff> changes,
        int? activeStopLine,
        DialogWatch.ConfirmationDecliner? decliner,
        out IReadOnlyList<LineWindow>? wrote
    )
    {
        const int InPlaceMostLines = 32;

        static void EnsureNotDeclined(DialogWatch.ConfirmationDecliner? activeDecliner)
        {
            if (activeDecliner?.Declined == true)
            {
                throw new InvalidOperationException("VBE reset prompt declined");
            }
        }

        if (changes.Count == 0)
        {
            wrote = [];
            return true;
        }

        var present = module.GetInt32("CountOfLines");
        var inPlaceFlags = new bool[changes.Count];

        for (var i = changes.Count - 1; i >= 0; i--)
        {
            var change = changes[i];
            var removing = change.Removing;

            if (change.At - 1 + removing > present)
            {
                removing = Math.Max(0, present - (change.At - 1));
            }

            var inPlace = removing == change.Removing
                && removing == change.Inserting
                && removing > 0
                && removing <= InPlaceMostLines;
            inPlaceFlags[i] = inPlace;

            var overlapsStop = activeStopLine is { } stopLine
                && removing > 0
                && change.Inserting > 0
                && stopLine >= change.At
                && stopLine < change.At + removing
                && !Core.Editor.BreakModeEditPlan.HasSharedLineLabel(change.Removed, change.Text);

            var deleted = false;
            var currentWindowLines = removing;
            var modifiedCurrentWindow = false;
            var insertedOnlyAfterAt = 0;
            var insertedOnlyAfterCount = 0;

            try
            {
                if (overlapsStop)
                {
                    // VBE7's ReplaceLine and DeleteLines-before-InsertLines both advance the
                    // execution pointer past the edited line(s) when the currently stopped line
                    // is replaced, silently skipping the developer's edit on Step/Continue (#607).
                    // Inserting replacement lines immediately AFTER the removed block and then
                    // deleting the old lines keeps the execution pointer on the first executable
                    // replacement line instead.
                    var stop = activeStopLine!.Value;
                    var offset = stop - change.At;

                    if (offset == 0)
                    {
                        module.Invoke("InsertLines", change.At + removing, change.Text);
                        EnsureNotDeclined(decliner);
                        currentWindowLines += change.Inserting;
                        modifiedCurrentWindow = true;
                        insertedOnlyAfterAt = change.At + removing;
                        insertedOnlyAfterCount = change.Inserting;

                        module.Invoke("DeleteLines", change.At, removing);
                        EnsureNotDeclined(decliner);
                        insertedOnlyAfterCount = 0;
                        currentWindowLines -= removing;
                    }

                    else
                    {
                        // Split at the stopped line: replace lines at/below the stop first via
                        // insert-after-then-delete, then replace lines strictly above the stop.
                        var newLines = change.Text.Split("\r\n", StringSplitOptions.None);
                        var oldLines = change.Removed.Split("\r\n", StringSplitOptions.None);
                        var preInsertCount = Math.Min(offset, newLines.Length);
                        var postRemoveCount = removing - offset;

                        if (preInsertCount < newLines.Length)
                        {
                            var postText = string.Join("\r\n", newLines[preInsertCount..]);
                            var postCount = newLines.Length - preInsertCount;
                            module.Invoke("InsertLines", stop + postRemoveCount, postText);
                            EnsureNotDeclined(decliner);
                            currentWindowLines += postCount;
                            modifiedCurrentWindow = true;
                            insertedOnlyAfterAt = stop + postRemoveCount;
                            insertedOnlyAfterCount = postCount;

                            module.Invoke("DeleteLines", stop, postRemoveCount);
                            EnsureNotDeclined(decliner);
                            insertedOnlyAfterCount = 0;
                            currentWindowLines -= postRemoveCount;
                        }

                        else
                        {
                            module.Invoke("DeleteLines", stop, postRemoveCount);
                            EnsureNotDeclined(decliner);
                            currentWindowLines -= postRemoveCount;
                            modifiedCurrentWindow = true;
                        }

                        if (preInsertCount == offset && offset <= InPlaceMostLines && oldLines.Length >= offset)
                        {
                            var preText = string.Join("\r\n", newLines[..preInsertCount]);
                            var preOld = string.Join("\r\n", oldLines[..offset]);
                            ReplaceLines(module, change.At, preText, preOld);
                            EnsureNotDeclined(decliner);
                            modifiedCurrentWindow = true;
                        }

                        else
                        {
                            module.Invoke("DeleteLines", change.At, offset);
                            EnsureNotDeclined(decliner);
                            currentWindowLines -= offset;
                            modifiedCurrentWindow = true;

                            if (preInsertCount > 0)
                            {
                                var preText = string.Join("\r\n", newLines[..preInsertCount]);
                                module.Invoke("InsertLines", change.At, preText);
                                EnsureNotDeclined(decliner);
                                currentWindowLines += preInsertCount;
                            }
                        }
                    }
                }

                else if (inPlace)
                {
                    ReplaceLines(module, change.At, change.Text, change.Removed);
                    EnsureNotDeclined(decliner);
                }

                else
                {
                    if (removing > 0)
                    {
                        module.Invoke("DeleteLines", change.At, removing);
                        EnsureNotDeclined(decliner);
                        deleted = true;
                    }

                    if (change.Inserting > 0)
                    {
                        module.Invoke("InsertLines", change.At, change.Text);
                        EnsureNotDeclined(decliner);
                    }
                }
            }

            catch
            {
                if (overlapsStop && modifiedCurrentWindow)
                {
                    try
                    {
                        if (insertedOnlyAfterCount > 0)
                        {
                            module.Invoke("DeleteLines", insertedOnlyAfterAt, insertedOnlyAfterCount);
                        }

                        else
                        {
                            if (currentWindowLines > 0)
                            {
                                module.Invoke("DeleteLines", change.At, currentWindowLines);
                            }

                            if (removing > 0)
                            {
                                module.Invoke("InsertLines", change.At, change.Removed);
                            }
                        }
                    }

                    catch (Exception restoreActive)
                    {
                        Log.Error("write: active break-mode window could not be restored", restoreActive);
                    }

                    RollbackBreakModeLines(module, changes, i, deletedCurrent: false);
                }

                else
                {
                    RollbackBreakModeLines(module, changes, i, deleted);
                }

                throw;
            }
        }

        // Trim any spurious trailing blank line VBE7 appends past the expected count.
        var expected = changes[0].TotalLines;
        var holding = module.GetInt32("CountOfLines");

        if (holding > expected)
        {
            var extra = holding - expected;
            var trailing = module.GetStringIndexed("Lines", expected + 1, extra);

            if (trailing is not null && string.IsNullOrWhiteSpace(trailing))
            {
                module.Invoke("DeleteLines", expected + 1, extra);
            }
        }

        var placed = new List<LineWindow>(changes.Count);
        var shift = 0;

        for (var i = 0; i < changes.Count; i++)
        {
            var change = changes[i];
            placed.Add(
                new LineWindow(
                    change.At + shift,
                    change.Inserting,
                    change.TotalLines,
                    change.Text,
                    change.At,
                    change.Removing,
                    InPlace: inPlaceFlags[i]
                )
            );
            shift += change.Inserting - change.Removing;
        }

        wrote = placed;
        return true;
    }

    private static void RollbackBreakModeLines(
        DispatchObject module,
        IReadOnlyList<Core.Editor.LineDiff> changes,
        int failedIndex,
        bool deletedCurrent
    )
    {
        try
        {
            if (deletedCurrent && failedIndex >= 0 && failedIndex < changes.Count)
            {
                var current = changes[failedIndex];

                if (current.Removing > 0)
                {
                    module.Invoke("InsertLines", current.At, current.Removed);
                }
            }

            // Windows are applied bottom-up (Count-1 down to 0). Only windows strictly after
            // failedIndex were completely applied (when failedIndex == -1, all windows 0..Count-1
            // were applied). Undoing in ascending index order keeps every earlier At aligned.
            var start = Math.Max(0, failedIndex + 1);

            for (var j = start; j < changes.Count; j++)
            {
                var applied = changes[j];

                if (
                    applied.Removing > 0
                    && applied.Inserting > 0
                    && !Core.Editor.BreakModeEditPlan.HasSharedLineLabel(applied.Text, applied.Removed)
                )
                {
                    // Insert-after-then-delete keeps VBE7's execution pointer on the restored
                    // statement when rolling back an active-line edit across a multi-module commit.
                    module.Invoke("InsertLines", applied.At + applied.Inserting, applied.Removed);
                    module.Invoke("DeleteLines", applied.At, applied.Inserting);
                }

                else if (applied.Removing == applied.Inserting && applied.Removing > 0)
                {
                    var before = applied.Removed.Split("\r\n");

                    for (var k = 0; k < before.Length; k++)
                    {
                        module.Invoke("ReplaceLine", applied.At + k, before[k]);
                    }
                }

                else
                {
                    if (applied.Inserting > 0)
                    {
                        module.Invoke("DeleteLines", applied.At, applied.Inserting);
                    }

                    if (applied.Removing > 0)
                    {
                        module.Invoke("InsertLines", applied.At, applied.Removed);
                    }
                }
            }
        }

        catch (Exception restore)
        {
            Log.Error("write: break-mode lines could not be restored", restore);
        }
    }

    /// <summary>
    /// The lines a text makes in a code module, as CountOfLines counts them: one more than its
    /// line breaks, a final break included - the VBE keeps the empty line after it. Measured on
    /// PerfFixture's Massive module (2026-10-13): text ending in a break, 64,802 breaks, and
    /// CountOfLines 64,803. Counting the final break as the end of the last line instead made the
    /// write's stale-baseline check fire on every write and read the whole module each time.
    /// </summary>
    private static int LineCount(string text)
    {
        if (text.Length == 0)
        {
            return 0;
        }

        return text
            .AsSpan()
            .Count('\n')
            + 1;
    }

    private static bool TryWriteLineDiff(
        DispatchObject module,
        string baseline,
        string text,
        out IReadOnlyList<LineWindow>? wrote
    )
    {
        // The most lines one window may hold before the module is replaced instead. It was 400,
        // on the belief that a replacement is no slower than a large insert; measured on
        // 2026-09-09, the editor takes a window of 400 lines in 57ms at 11,000 lines and 242ms
        // at 65,000, and a window of 1,000 that went wholesale instead cost 1.5 seconds and a
        // full minute. What the editor charges for is every line it is handed, so a window is
        // never dearer than the replacement, and the cap is where a paste stops being an edit.
        const int LargestDiffLines = 5000;

        // How many windows one write may be before it is a replacement after all. Each is two
        // calls into the editor; a replacement of a large module is seconds (lessons 77), so
        // even thirty windows are the cheaper answer by far.
        const int MostDiffWindows = 32;

        wrote = null;

        var windows = Core.Editor.LineDiff.Windows(baseline, text, LargestDiffLines, MostDiffWindows);

        if (windows is null)
        {
            return false;
        }

        if (windows.Count == 0)
        {
            // The module already holds exactly this. Nothing is written, so there is nothing to
            // read back and nothing that could have been converted on the way in.
            return true;
        }

        // Never ask to delete lines that are not there.
        //
        // An EMPTY module has CountOfLines 0, but an empty text is one empty line - so the window
        // says "delete 1 from line 1" and the editor refuses the whole write with "Invalid
        // procedure call or argument". Nothing is written, and the only place it is said is the
        // log: the write route's reply looks like every other success. It took the code out of
        // the first module of every fixture built through the door, leaving a workbook that
        // looked right and no longer exercised what it existed for (2026-08-07).
        var present = module.GetInt32("CountOfLines");
        var inPlaceWindows = new bool[windows.Count];

        // FROM THE LAST WINDOW TO THE FIRST. Every window is addressed in the baseline's
        // numbering, and a window only moves the lines below it, so writing them bottom-up keeps
        // every address true until it is used. A failure after another window has already gone
        // in leaves the module between two texts, and the one honest recovery is the baseline
        // put back whole.
        for (
            var w = windows.Count - 1;
            w >= 0;
            w--
        )
        {
            var diff = windows[w];
            var removing = diff.Removing;

            if (diff.At - 1 + removing > present)
            {
                removing = Math.Max(0, present - (diff.At - 1));
            }

            // LINE FOR LINE where the window neither grows nor shrinks, which is what typing
            // produces: those lines still exist afterwards, and the breakpoint record puts their
            // breakpoints back once the write is done, where a deleted line's are gone for good.
            // Clamped windows and large ones take the two calls below as before.
            var inPlace = removing == diff.Removing
                && removing == diff.Inserting
                && removing > 0
                && removing <= InPlaceMostLines;
            inPlaceWindows[w] = inPlace;

            try
            {
                if (inPlace)
                {
                    ReplaceLines(module, diff.At, diff.Text, diff.Removed);
                    continue;
                }

                if (removing > 0)
                {
                    module.Invoke("DeleteLines", diff.At, removing);
                }

                // ON THE COUNT, not on whether the text is empty: one empty line is a line, and
                // reading it as nothing to insert drops the blank line at the end of a text that
                // ends with an ending - which is how a file on disk ends, so an import lost it.
                if (diff.Inserting > 0)
                {
                    try
                    {
                        module.Invoke("InsertLines", diff.At, diff.Text);
                    }

                    catch
                    {
                        // The lines just removed, back where they were. They are at most
                        // LargestDiffLines, and the window is already in hand, so this costs one
                        // call and no read at all.
                        if (removing > 0 && diff.Removed.Length > 0)
                        {
                            try
                            {
                                module.Invoke("InsertLines", diff.At, diff.Removed);
                            }

                            catch (Exception putBack)
                            {
                                Log.Error("write: a removed window could not be put back", putBack);
                            }
                        }

                        throw;
                    }
                }
            }

            catch when (w < windows.Count - 1)
            {
                if (!PutModuleBack(module, baseline))
                {
                    Log.Error(
                        $"write: the module is left between two texts: {windows.Count - 1 - w} of {windows.Count} windows went in"
                    );
                }

                throw;
            }
        }

        // THE LINE THE EDITOR ADDS. A whole-module write learned on 2026-08-21 that InsertLines
        // leaves a blank line after a text holding a `Declare` broken over a continuation, and
        // trims it (FillEmptyModule). A window that runs to the end of the module gets the same
        // blank line, which the fidelity suite found the day the cap rose past its 480-line
        // module (2026-09-09): anything past the count that was handed over was added by the
        // editor, and none of it was asked for.
        var expected = windows[0].TotalLines;
        var holding = module.GetInt32("CountOfLines");

        if (holding > expected)
        {
            var extra = holding - expected;
            var trailing = module.GetStringIndexed("Lines", expected + 1, extra);

            if (trailing is not null && string.IsNullOrWhiteSpace(trailing))
            {
                module.Invoke("DeleteLines", expected + 1, extra);
            }
        }

        // Where each window stands NOW, for the read-back: the ones above it moved it by what
        // they inserted less what they removed.
        var placed = new List<LineWindow>(windows.Count);
        var shift = 0;

        for (var w = 0; w < windows.Count; w++)
        {
            var diff = windows[w];
            placed.Add(
                new LineWindow(
                    diff.At + shift,
                    diff.Inserting,
                    diff.TotalLines,
                    diff.Text,
                    diff.At,
                    diff.Removing,
                    inPlaceWindows[w]
                )
            );
            shift += diff.Inserting - diff.Removing;
        }

        wrote = placed;
        return true;
    }

    /// <summary>
    /// Whether the module holds exactly the windows that were just written to it, and nothing
    /// else moved: the line count is what the write expected, and each window reads back
    /// character for character. False for anything else - the editor tidied the text, converted
    /// a character it cannot store, or added a line somewhere - and the caller then reads the
    /// whole module, which is what it used to do unconditionally.
    /// </summary>
    private static bool WindowsCameBackIntact(DispatchObject module, IReadOnlyList<LineWindow> wrote)
    {
        try
        {
            if (wrote.Count > 0 && module.GetInt32("CountOfLines") != wrote[0].TotalLines)
            {
                return false;
            }

            foreach (var window in wrote)
            {
                // A pure deletion: the count above is the whole check.
                if (window.Count == 0)
                {
                    continue;
                }

                if (
                    !string.Equals(
                        module.GetStringIndexed("Lines", window.At, window.Count),
                        window.Text,
                        StringComparison.Ordinal
                    )
                )
                {
                    return false;
                }
            }

            return true;
        }

        catch (Exception ex)
        {
            // A module that will not answer about its own lines is one to read whole.
            Log.Info($"write: a written window could not be read back ({ex.GetType().Name})");
            return false;
        }
    }

    /// <summary>
    /// Breakpoints the developer has set, by module.
    ///
    /// Kept here because the editor does not expose them. It has a command that toggles the one at
    /// its caret and no way at all to ask which lines carry one, so the only way to draw them is to
    /// remember every toggle that went through us. The surface is the only way to set one now that
    /// the native panes are covered, so this stays in step in practice; a breakpoint set some other
    /// way would be real and undrawn, which is why this is a record of what we did rather than a
    /// claim about what the editor holds.
    /// </summary>
    ///
    /// KEYED BY WORKBOOK AND MODULE, through WrittenKey, not by module name. Two open workbooks
    /// can each hold a `Helpers`, and keyed by name alone a breakpoint set in one was reported
    /// against the other: the dot drew on the wrong module and a run that should have stopped did
    /// not. Fifth defect of that shape in this codebase (2026-08-07), and the last of the ones
    /// that were known.
    private readonly Dictionary<string, BreakpointRecord> _breakpoints = new(StringComparer.Ordinal);

    /// <summary>
    /// One module's breakpoints, with the names AS SPELLED beside them.
    ///
    /// The key is lowercased, because two workbooks holding `Helpers` and `helpers` are holding
    /// the same module as far as VBA is concerned. Reporting the key back is what a first version
    /// did, and the `breakpoints` route then answered `helpers @ renamefixture.xlsm` - so a
    /// caller comparing against the name the product shows found nothing, which is a door that
    /// mangles its own answers. The spellings are kept so the route can hand back what a
    /// developer would recognise (2026-08-08).
    /// </summary>
    private sealed record BreakpointRecord(string Module, string? Project, SortedSet<int> Lines);

    /// <summary>The breakpoint key for a module of a workbook. Null project means the shown one.</summary>
    private string BreakpointKey(string module, string? projectDisplay = null) =>
        WrittenKey(module, projectDisplay ?? DisplayFromProjectId(_shownProject));

    /// <summary>The lines recorded for a module of a workbook, empty when it has none.</summary>
    private SortedSet<int> BreakpointsFor(string module, string? projectDisplay = null) =>
        _breakpoints.TryGetValue(BreakpointKey(module, projectDisplay), out var found) ? found.Lines : [];

    /// <summary>Whether execution was stopped last time it was looked at.</summary>
    private bool _inBreak;

    /// <summary>
    /// Whether an evaluation of ours raised a compile error, which drops the project out of design
    /// mode a moment after the evaluation has returned.
    ///
    /// Set on the way OUT, because that is where the compile error is seen, and acted on the way
    /// IN to the next evaluation, because that is where nothing is in flight to race.
    /// </summary>
    private volatile bool _immediateLeftItStopped;

    /// <summary>
    /// Whether the immediate window has already asked for a Reset during THIS stopped session.
    ///
    /// The pair below is how "did the reset work" gets answered without guessing at a duration.
    /// Asking is recorded here; arriving back a whole evaluation later, still stopped, is what
    /// proves it did not take.
    /// </summary>
    private bool _immediateResetAsked;

    /// <summary>
    /// Whether that Reset was refused, so it should stop asking.
    ///
    /// Both are cleared the moment the project is seen out of break mode, whoever got it there:
    /// the refusal is a fact about ONE stopped session, not about the session that follows it.
    /// </summary>
    private bool _immediateResetRefused;

    /// <summary>
    /// The stop the surface caret was last moved to, as "module:line". The debug poll runs the
    /// stop path every 150ms for as long as the break lasts, and the caret may only follow a
    /// stop ONCE - a caret re-set per tick would take the caret back from the developer the
    /// moment they clicked anywhere else mid-break.
    /// </summary>
    private (string? ProjectId, string Module, int Line)? _lastStopFollowed;

    /// <summary>Project modes, as the editor numbers them.</summary>
    private const int RunMode = 0;
    private const int BreakMode = 1;
    private const int DesignMode = 2;

    /// <summary>
    /// Brings a code pane of a STOPPED project forward, so the editor's project-scoped commands
    /// have it to act on, and answers which project that was.
    ///
    /// <see cref="ProjectModeNow"/> reads the ACTIVE project, which is the right reading for
    /// "may this be edited" and the wrong one for "is anything stopped": with two workbooks open
    /// the stopped one need not be the one the editor is attending to, and every command that
    /// would leave the break is aimed at the one it is. This looks at all of them.
    ///
    /// Null when nothing is stopped, or when nothing in the stopped project would come forward -
    /// both of which mean the caller has nothing further to try.
    /// </summary>
    private string? AttendToStoppedProject()
    {
        try
        {
            using var projects = _editor.GetObject("VBProjects");
            var count = projects?.GetInt32("Count") ?? 0;

            for (var i = 1; i <= count; i++)
            {
                using var project = projects!.GetItem(i);

                if (project is null)
                {
                    continue;
                }

                int mode;

                try
                {
                    mode = project.GetInt32("Mode");
                }

                catch (Exception)
                {
                    // A project that will not say is not one to reach into.
                    continue;
                }

                if (mode == DesignMode)
                {
                    continue;
                }

                var name = project.GetString("Name") ?? $"project {i}";
                using var components = project.GetObject("VBComponents");
                var componentCount = components?.GetInt32("Count") ?? 0;

                for (var c = 1; c <= componentCount; c++)
                {
                    using var component = components!.GetItem(c);
                    using var module = component?.GetObject("CodeModule");

                    // Reading CodePane opens one where none was open, which is what makes this
                    // work at all on a project whose windows the developer never touched.
                    using var pane = module?.GetObject("CodePane");

                    if (pane is null)
                    {
                        continue;
                    }

                    pane.Invoke("Show");

                    try
                    {
                        _editor.SetObject("ActiveCodePane", pane);
                    }

                    catch (Exception ex)
                    {
                        Log.Info($"stopped project: {name} would not take the active pane " + $"({ex.GetType().Name})");
                    }

                    ScheduleReclaimStolenFocus();
                    return name;
                }

                Log.Info($"stopped project: {name} is stopped and has no code pane to bring forward");
                return null;
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"stopped project: the projects would not be walked ({ex.GetType().Name})");
        }

        return null;
    }

    /// <summary>
    /// The procedure the native caret is sitting in, or null when it is not in one.
    ///
    /// Asked of the EDITOR, through the code module's own ProcOfLine, rather than of the
    /// analyzer: this is the same question the Run command answers for itself, so the same
    /// source gives the same answer, and it cannot be stale the way a parsed outline can be
    /// between a keystroke and the next analysis pass.
    /// </summary>
    private string? ProcedureAtCaret()
    {
        try
        {
            using var pane = _editor.GetObject("ActiveCodePane");

            if (pane is null)
            {
                return null;
            }

            Span<int> selection = stackalloc int[4];
            pane.InvokeInt32s("GetSelection", selection);
            var line = selection[0];

            if (line < 1)
            {
                return null;
            }

            using var module = pane.GetObject("CodeModule");

            // vbext_pk_Proc: the procedure itself rather than a Property Get or Let leg, which is
            // what Run acts on. A line outside every procedure raises rather than answering, and
            // that raise IS the answer.
            var found = module?.CallToString("ProcOfLine", line, 0);
            return string.IsNullOrWhiteSpace(found) ? null : found;
        }

        catch (Exception)
        {
            // The declarations section answers by raising. So does a pane mid-teardown, and both
            // mean the same thing here: there is nothing under the caret to run.
            return null;
        }
    }

    /// <summary>When an execution command (Run, Step, Run to Cursor) was last issued.</summary>
    private long _lastExecutionLaunchAt;

    /// <summary>The active project's mode right now, read fresh; design when nothing answers.</summary>
    private int ProjectModeNow()
    {
        try
        {
            using var project = _editor.GetObject("ActiveVBProject");
            return project?.GetInt32("Mode") ?? DesignMode;
        }

        catch
        {
            return DesignMode;
        }
    }

    /// <summary>
    /// Reads the execution mode of a specific project by id, or falls back to the active project.
    /// </summary>
    private int ProjectModeOf(string? projectId)
    {
        if (string.IsNullOrEmpty(projectId))
        {
            return ProjectModeNow();
        }

        try
        {
            using var projects = _editor.GetObject("VBProjects");

            if (projects is not null)
            {
                var count = projects.GetInt32("Count");

                for (var i = 1; i <= count; i++)
                {
                    using var project = projects.GetItem(i);

                    if (project is null)
                    {
                        continue;
                    }

                    var id = ProjectReader.Identity(project).Id;

                    if (string.Equals(id, projectId, StringComparison.OrdinalIgnoreCase))
                    {
                        return project.GetInt32("Mode");
                    }
                }
            }
        }

        catch
        {
            // Fall through to the active project mode.
        }

        return ProjectModeNow();
    }

    /// <summary>
    /// Highest-priority execution mode across all open VBA projects: BreakMode beats RunMode,
    /// which beats DesignMode. Prevents a non-active running workbook from reading as DesignMode.
    /// </summary>
    private int EffectiveProjectMode()
    {
        var active = ProjectModeNow();

        if (active == BreakMode)
        {
            return BreakMode;
        }

        var result = active;

        try
        {
            using var projects = _editor.GetObject("VBProjects");

            if (projects is not null)
            {
                var count = projects.GetInt32("Count");

                for (var i = 1; i <= count; i++)
                {
                    using var project = projects.GetItem(i);
                    var mode = project?.GetInt32("Mode") ?? DesignMode;

                    if (mode == BreakMode)
                    {
                        return BreakMode;
                    }

                    if (mode == RunMode)
                    {
                        result = RunMode;
                    }
                }
            }
        }

        catch
        {
            // Keep the active project's mode when enumeration is briefly unavailable.
        }

        return result;
    }

    /// <summary>Records the start of a VBA execution launch for Designer run guards (#563, #565).</summary>
    private long NoteExecutionLaunch()
    {
        var now = Environment.TickCount64;
        _lastExecutionLaunchAt = now;
        FormDesignService.LastExecutionLaunchAt = now;
        return now;
    }

    /// <summary>
    /// Clears a synchronous launch timestamp (such as Immediate evaluation) once execution finishes
    /// cleanly in Design Mode with no running UserForm, so subsequent Designer edits are not
    /// blocked by the async F5 post-launch grace window.
    /// </summary>
    private void ClearCompletedExecutionLaunch(long launchStamp)
    {
        if (launchStamp <= 0 || AnyProjectExecutingOrBusy() || Diagnostics.DialogWatch.HasAnyRunningForm())
        {
            return;
        }

        if (_lastExecutionLaunchAt == launchStamp)
        {
            _lastExecutionLaunchAt = 0;
        }

        if (FormDesignService.LastExecutionLaunchAt == launchStamp)
        {
            FormDesignService.LastExecutionLaunchAt = 0;
        }
    }

    /// <summary>True when any open VBA project is executing, or VBE7 is busy/refuses mode reads (fail closed).</summary>
    private bool AnyProjectExecutingOrBusy()
    {
        try
        {
            var sawDesignProject = false;
            using var active = _editor.GetObject("ActiveVBProject");

            if (active is not null)
            {
                try
                {
                    if (active.GetInt32("Mode") != DesignMode)
                    {
                        return true;
                    }

                    sawDesignProject = true;
                }

                catch (COMException ex) when (!DesignerRunGuard.IsComBusyHResult(ex.HResult))
                {
                    // Fall through to full VBProjects scan if ActiveVBProject is a quirky extender.
                }
            }

            using var projects = _editor.GetObject("VBProjects");

            if (projects is not null)
            {
                var count = projects.GetInt32("Count");

                for (var i = 1; i <= count; i++)
                {
                    try
                    {
                        using var project = projects.GetItem(i);

                        if (project is null)
                        {
                            continue;
                        }

                        if (project.GetInt32("Mode") != DesignMode)
                        {
                            return true;
                        }

                        sawDesignProject = true;
                    }

                    catch (COMException ex) when (!DesignerRunGuard.IsComBusyHResult(ex.HResult))
                    {
                        // Ignore non-busy Mode errors on an unrelated add-in/extender project (#632).
                    }
                }

                if (count > 0 && !sawDesignProject)
                {
                    return true;
                }
            }

            return false;
        }

        catch
        {
            // Fail closed: COM busy/rejection during run must block Designer teardown.
            return true;
        }
    }

    /// <summary>
    /// True when accessing <c>VBComponent.Designer</c> or hiding <c>DesignerWindow</c> must be
    /// skipped because a VBA project or runtime UserForm is active or launching (#563, #565).
    /// </summary>
    private bool IsDesignerAccessBlocked(bool ignoreRecentLaunch = false) =>
        DesignerRunGuard.ShouldBlockDesignerAccess(
            anyProjectExecuting: AnyProjectExecutingOrBusy(),
            runningFormVisible: DialogWatch.HasAnyRunningForm(),
            designerRunStanding: _designerRunStanding is not null,
            nowMs: Environment.TickCount64,
            lastExecutionLaunchMs: _lastExecutionLaunchAt,
            ignoreRecentLaunch: ignoreRecentLaunch,
            lastRunningFormSeenMs: DialogWatch.LastRunningFormSeenAt
        );

    /// <summary>
    /// The window of a visible UserForm this process is showing (ThunderDFrame is the runtime
    /// form's own class), or 0 when none stands.
    /// </summary>
    private static nint FindStandingFormWindow() => DialogWatch.RunningFormHandle(null);

    /// <summary>How often the execution state is looked at while anything might be running.</summary>
    private const uint DebugPollMilliseconds = 150;

    /// <summary>How often the editor's Immediate window is read while it is being looked at.</summary>
    private const uint ImmediatePollMilliseconds = 300;

    /// <summary>
    /// Polls left before watching stops.
    ///
    /// Running a procedure does not block the call that started it: the command returns and the
    /// code runs afterwards, so the state at the moment the command was issued is always "not
    /// running yet". Checking once found nothing every time, and the stopped line never appeared.
    /// Watching for a while after is the only way to see the transition, and it stops on its own
    /// so that a host sitting idle is not polled forever.
    /// </summary>
    private int _pollsRemaining;

    /// <summary>
    /// The shown module's lines, as the surface holds them - which is what the developer is
    /// clicking in, and so what the breakpoint rule has to be judged against.
    ///
    /// Empty when there is no document, which the rule reads as "no line can carry one": a
    /// margin click on nothing is not a breakpoint.
    /// </summary>
    private string[] SurfaceLines() =>
        _editorSurface?.Text is { } text
            ? text
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Split('\n')
            : [];

    /// <summary>Moves every record keyed by a component's old name to its new one.</summary>
    private void AdoptRename(string oldName, string newName, string? projectId = null)
    {
        var effectiveProject = projectId ?? _shownProject;
        bool MatchesProject(string? candidate) =>
            effectiveProject is null
                || (candidate is null
                    ? string.Equals(effectiveProject, _shownProject, StringComparison.OrdinalIgnoreCase)
                    : string.Equals(candidate, effectiveProject, StringComparison.OrdinalIgnoreCase));

        ModuleSyncService.InvalidateExportedHeaders(effectiveProject, oldName);
        ModuleSyncService.InvalidateExportedHeaders(effectiveProject, newName);
        ClearBreakEditCaches();

        // EVERY RENAME PATH FUNNELS THROUGH HERE - the strip's, the panel's (Name) row, the
        // component route and the undo - which is why the change log is told here and nowhere
        // else. A rename moves the module's entry rather than starting another, so a module
        // renamed and then written reads as one module that changed its name.
        RecordChange(newName, effectiveProject, Core.Changes.ChangeKind.Renamed, null, null, from: oldName);

        var display = DisplayFromProjectId(effectiveProject);

        if (_writtenModules.Remove(WrittenKey(oldName, display), out var baseline))
        {
            _writtenModules[WrittenKey(newName, display)] = baseline;
        }

        if (
            display is not null
                && MatchesProject(_shownProject)
                && _writtenModules.Remove(WrittenKey(oldName, null), out var bareBaseline)
        )
        {
            _writtenModules[WrittenKey(newName, null)] = bareBaseline;
        }

        if (display is not null && _savedBaselines.Remove(BaselineKey(display, oldName), out var savedBaseline))
        {
            _savedBaselines[BaselineKey(display, newName)] = savedBaseline;
        }

        if (display is not null && _lastPublishedDirtyByDoc.Remove(BaselineKey(display, oldName), out var lastDirty))
        {
            _lastPublishedDirtyByDoc[BaselineKey(display, newName)] = lastDirty;
        }

        _pendingSaveAsClose.AdoptComponentRename(display, oldName, newName);

        if (_breakpoints.Remove(WrittenKey(oldName, display), out var moving))
        {
            _breakpoints[WrittenKey(newName, display)] = moving with { Module = newName };
        }

        if (
            display is not null
                && MatchesProject(_shownProject)
                && _breakpoints.Remove(WrittenKey(oldName, null), out var bareBreakpoints)
        )
        {
            _breakpoints[WrittenKey(newName, null)] = bareBreakpoints with { Module = newName };
        }

        if (_pendingBreakpointRestores.Count > 0)
        {
            var rekeyed = _pendingBreakpointRestores
                .Select(
                    entry => string.Equals(entry.Component, oldName, StringComparison.OrdinalIgnoreCase)
                        && MatchesProject(entry.ProjectId)
                        ? (newName, entry.ProjectId, entry.Line)
                        : entry
                )
                .ToList();
            _pendingBreakpointRestores.Clear();

            foreach (var entry in rekeyed)
            {
                _pendingBreakpointRestores.Enqueue(entry);
            }
        }

        for (var index = 0; index < _deferredBreakpointRestores.Count; index++)
        {
            var entry = _deferredBreakpointRestores[index];

            if (
                string.Equals(entry.Component, oldName, StringComparison.OrdinalIgnoreCase)
                && MatchesProject(entry.ProjectId)
            )
            {
                _deferredBreakpointRestores[index] = (newName, entry.ProjectId, entry.Line);
            }
        }

        if (_pendingUserBreakpointToggles.Count > 0)
        {
            var rekeyedToggles = _pendingUserBreakpointToggles
                .Select(
                    entry => string.Equals(entry.Component, oldName, StringComparison.OrdinalIgnoreCase)
                        && MatchesProject(entry.ProjectId)
                        ? (newName, entry.ProjectId, entry.Line)
                        : entry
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
            && string.Equals(ret.Component, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(ret.ProjectId)
        )
        {
            _returnAfterDeferredRestore = (newName, ret.ProjectId, ret.Line, ret.Column);
        }

        if (_saidAboutWrite.Remove(WrittenKey(oldName, display), out var saidWrite))
        {
            _saidAboutWrite[WrittenKey(newName, display)] = saidWrite;
        }

        if (_saidAboutConversion.Remove(WrittenKey(oldName, display), out var saidConv))
        {
            _saidAboutConversion[WrittenKey(newName, display)] = saidConv;
        }

        if (
            _selectionToPutBack is { } sel
            && string.Equals(sel.Component, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(_shownProject)
        )
        {
            _selectionToPutBack = sel with { Component = newName };
        }

        if (
            string.Equals(_propertiesTarget, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(_propertiesProject)
        )
        {
            _propertiesTarget = newName;
        }

        for (var index = 0; index < _designerTabs.Count; index++)
        {
            if (
                string.Equals(_designerTabs[index].Module, oldName, StringComparison.OrdinalIgnoreCase)
                && MatchesProject(_designerTabs[index].ProjectId)
            )
            {
                var tabProject = _designerTabs[index].ProjectId;
                _designerTabs[index] = (newName, tabProject);

                if (_designerFingerprints.Remove(DesignerFingerprintKey(tabProject, oldName), out var shape))
                {
                    _designerFingerprints[DesignerFingerprintKey(tabProject, newName)] = shape;
                }
            }
        }

        if (
            _activeDesignerTab is { } shownTab
            && string.Equals(shownTab.Module, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(shownTab.ProjectId)
        )
        {
            _activeDesignerTab = (newName, shownTab.ProjectId);
        }

        var wasShowing = string.Equals(_editorSurface?.Module, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(_shownProject);
        _editorSurface?.AdoptRename(oldName, newName, display);

        for (var index = 0; index < _historyTabs.Count; index++)
        {
            if (
                string.Equals(_historyTabs[index].Module, oldName, StringComparison.OrdinalIgnoreCase)
                && MatchesProject(_historyTabs[index].ProjectId)
            )
            {
                _historyTabs[index] = _historyTabs[index] with { Module = newName };
            }
        }

        if (
            _activeHistoryTab is { } shownHistory
            && string.Equals(shownHistory.Module, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(shownHistory.ProjectId)
        )
        {
            _activeHistoryTab = shownHistory with { Module = newName };
        }

        if (
            string.Equals(_lastNativeActive.Module, oldName, StringComparison.OrdinalIgnoreCase)
            && MatchesProject(_lastNativeActive.Project)
        )
        {
            _lastNativeActive = (newName, _lastNativeActive.Project);
        }

        Log.Info($"properties: {oldName} renamed to {newName}");

        if (wasShowing)
        {
            ShowModuleInSurface(newName, effectiveProject);
        }

        else
        {
            PublishProperties();
        }

        ComponentsChanged();
    }

    /// <summary>
    /// The workbook's components changed: everything that has to follow, in one place.
    ///
    /// THE TAB STRIP AND THE EXPLORER TREE ARE SEPARATE PUBLISHES, and the analyzer is a third
    /// thing again. Nothing refreshes on its own, so every site that adds, removes or renames a
    /// component has to say so - and each one remembering a different subset is exactly how this
    /// went wrong twice in one day: inserting a component from the page refreshed neither the
    /// strip nor the tree, and the first version of the `component` route refreshed the strip
    /// only, leaving the explorer listing three components while the strip showed eight.
    ///
    /// So there is one method, and the question "did you remember to refresh the tree" has one
    /// answer (the developer, 2026-08-07: any touch to the modules in a workbook must refresh the
    /// tree and the surface, and any relevant panes).
    /// </summary>
    private void ComponentsChanged()
    {
        FormDesignService.InvalidateControlMembers();
        PublishModules();
        PublishProjects();

        // The Properties panel is one of those relevant panes, and it was the one left out: it
        // holds the name of whatever it was last aimed at, so a removal took a component out of
        // the tree and left the panel describing it (reported 2026-08-15). After the two publishes
        // above, because the first prunes the surface's documents and this reads what they left.
        PublishProperties();

        _analysis?.Reanalyse();
    }

    /// <summary>What the Locals panel last got, so unchanged readings send nothing.</summary>
    private string? _lastLocalsKey;
}
