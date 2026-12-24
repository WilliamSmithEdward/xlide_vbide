using System.Text.Json;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Inbound message dispatch, editor lifecycle, live editing, and outbound transport for
/// <see cref="EditorSurface"/>.
/// </summary>
internal sealed partial class EditorSurface : IDisposable
{
    private void OnMessage(string payload)
    {
        try
        {
            using var document = JsonDocument.Parse(payload);
            var root = document.RootElement;

            if (
                root.ValueKind != JsonValueKind.Object
                || !root.TryGetProperty("type", out var type)
                || type.ValueKind != JsonValueKind.String
                || type.GetString() is not { } messageType
            )
            {
                return;
            }

            // Traffic in, one line per message. Bursts of identical shapes collapse in the log;
            // the payload length keeps two different edits from reading as a repeat.
            Log.Verbose($"page -> {messageType}, {payload.Length} chars");

            if (!TryHandleEditorMessage(messageType, root) && !TryHandleLanguageMessage(messageType, root))
            {
                TryHandleWorkbenchMessage(messageType, root);
            }
        }

        catch (Exception ex) when (ex is JsonException or InvalidOperationException)
        {
            Log.Warn("editor surface: a message from the page was not valid");
        }
    }

    private bool TryHandleEditorMessage(string messageType, JsonElement root)
    {
        switch (messageType)
        {
            case "ready":
                _loaded = true;
                HotkeyRecordingChanged?.Invoke(false);

                // A fresh page has the default chrome, whatever was last said to the
                // page before it; the cache would otherwise skip re-saying it. The same
                // goes for every state message: a reloaded page holds none of them.
                _chromeSent = null;
                _sentByKind.Clear();
                _lastFindings = null;
                _lastMarkers.Clear();
                PowerQueryModalStateChanged?.Invoke(false);
                PowerQueryDirtyStateChanged?.Invoke(false);
                Log.Info($"editor surface: ready{DescribeTimings(root)}");
                PageBuildStamp = root.TryGetProperty("timings", out var readyTimings)
                    && readyTimings.ValueKind == JsonValueKind.Object
                    && readyTimings.TryGetProperty("build", out var readyBuild)
                    && readyBuild.ValueKind == JsonValueKind.String
                    ? readyBuild.GetString()
                    : null;

                // Every live document is (re)opened before anything held is flushed: a page
                // that reloaded mid-session lost its models, and the messages behind it -
                // squiggles, tabs - land on models, so the models come first. An open the
                // page already has is adopted idempotently.
                foreach (var doc in _docs.Values.ToArray())
                {
                    PostOpenDocument(doc);
                }

                Flush();

                // Only now is the browser worth looking at: the page is styled and has its
                // flushed state. Retire and scrub the loader BEFORE revealing the browser
                // child so WS_CLIPCHILDREN does not leave stale "xlide" pixels in the
                // overlay's backing surface.
                _overlay?.HideLoader();
                _browser?.Reveal();
                Ready?.Invoke();
                return true;

            case "selectionChanged":
                if (root.TryGetProperty("startLine", out var line) && line.TryGetInt32(out var caretLine))
                {
                    // Leaving an edited line settles it: the deferred pass runs now, while
                    // staying on the line keeps the engine free for the completions and
                    // call tips the typing is asking for.
                    if (caretLine != CaretLine && _changedSinceLiveAnalysis)
                    {
                        _overlay?.StartAnalyseTimer(1);
                    }

                    // And it commits a line held for a document under AutoSave (#94).
                    if (_heldForLineLeave is { } held && (_activeKey != held.DocKey || caretLine != held.CaretLine))
                    {
                        _heldForLineLeave = null;
                        _overlay?.StartWriteTimer(1);
                    }

                    var leftLine = caretLine != CaretLine;
                    CaretLine = caretLine;
                    CaretColumn = root.TryGetProperty("startColumn", out var column)
                        && column.TryGetInt32(out var caretColumn)
                        ? caretColumn
                        : 1;
                    CaretEndLine = root.TryGetProperty("endLine", out var endLineProp)
                        && endLineProp.TryGetInt32(out var endLine)
                        && endLine >= 1
                        ? endLine
                        : CaretLine;
                    CaretEndColumn = root.TryGetProperty("endColumn", out var endColProp)
                        && endColProp.TryGetInt32(out var endCol)
                        && endCol >= 1
                        ? endCol
                        : CaretColumn;

                    // After the properties update, so whatever this triggers reads the
                    // caret as settled, not as it was.
                    CaretLineSettled?.Invoke(caretLine);

                    // The line just left may hold the VBE's rewrite still to be shown.
                    if (leftLine)
                    {
                        OfferStoredLinesOnLineLeave();
                    }
                }

                return true;

            case "contentChanged":
                {
                    var editTimer = System.Diagnostics.Stopwatch.StartNew();

                    try
                    {
                        HandleContentChanged(root);
                    }

                    finally
                    {
                        Diagnostics.PerfCounters.Edit(editTimer.Elapsed.Ticks / 10);
                    }

                    return true;
                }

            case "documentText":
                {
                    // The page's whole text, asked for when the shadow lost track of it. Taken
                    // only for the text this side last sent: an answer from before a later sync
                    // describes a model the page has replaced since, and a fresh ask follows that.
                    if (
                        root.TryGetProperty("moduleName", out var resentName)
                        && resentName.GetString() is { Length: > 0 } resentModule
                        && _docs.TryGetValue(
                            DocKey(
                                resentModule,
                                root.TryGetProperty("project", out var resentProject) ? resentProject.GetString() : null
                            ),
                            out var resentDoc
                        )
                        && root.TryGetProperty("text", out var resentText)
                        && resentText.GetString() is { } pageText
                        && root.TryGetProperty("seq", out var resentSeq)
                        && resentSeq.TryGetInt32(out var pageSeq)
                        && pageSeq == resentDoc.Seq
                    )
                    {
                        Log.Info(
                            $"surface: {resentModule}: took the page's {pageText.Length} character(s) over a copy of {resentDoc.Text.Length}"
                        );
                        resentDoc.Text = pageText;
                        resentDoc.Mirrored = true;
                        LiveTextPushed?.Invoke(resentDoc.Module, resentDoc.Project, pageText, null, null);

                        if (!resentDoc.WriteRefused)
                        {
                            resentDoc.Unwritten = true;
                            _overlay?.StartWriteTimer(WriteDelayMilliseconds);
                        }

                        _changedSinceLiveAnalysis = true;
                        _overlay?.StartAnalyseTimer(LiveAnalysisDelayMilliseconds);
                    }

                    return true;
                }

            case "activateModule":
                if (
                    root.TryGetProperty("moduleName", out var requested)
                    && requested.GetString() is { Length: > 0 } name
                )
                {
                    var requestedProject = root.TryGetProperty("project", out var wanted) ? wanted.GetString() : null;
                    var requestedFace = root.TryGetProperty("face", out var facing) ? facing.GetString() : null;

                    /*
                     * AN ANSWER TO A TAB LIST THAT HAS BEEN REPLACED IS NOT A REQUEST.
                     *
                     * Two of the page's activations are not the developer's: when a list
                     * closes the tab it was showing it falls back to the one it showed
                     * before, and when a list names nothing active it says what it is
                     * showing instead. Both are answers to one particular list, and both
                     * reached here after the host had moved on: a pane closed, the list
                     * went out naming nothing, the host then added a class and showed it,
                     * and the page's answer to the earlier list arrived 80ms later and was
                     * obeyed. The surface went back to the module before in every round of
                     * the probe that found it, and the leak sweep met it as "waiting for
                     * the page to show LeakField" whenever nothing navigated after it
                     * (2026-09-22). How late the answer lands depends on how busy the page
                     * is, so a quiet session can hide it and a large project cannot.
                     *
                     * The page says which list it was answering. An older one is left alone:
                     * the page has the newer list too, and makes its choice again from that,
                     * which names an active module or asks again for the one it shows. The
                     * developer's own clicks carry no answer and are always taken.
                     */
                    if (
                        root.TryGetProperty("answering", out var answering)
                        && answering.TryGetInt64(out var answered)
                        && answered < _modulesRevision
                    )
                    {
                        Log.Info(
                            $"surface: activate {name} was the page's answer to tab list {answered}, "
                                + $"and list {_modulesRevision} has gone out since; left alone"
                        );
                        return true;
                    }

                    Log.Info(
                        $"surface: activate {name} requested"
                            + (requestedProject is null ? string.Empty : $" in {requestedProject}")
                            + (requestedFace is null ? string.Empty : $" ({requestedFace})")
                    );
                    ModuleRequested?.Invoke(name, requestedProject, requestedFace);
                }

                return true;

            case "navigate":
                OnNavigate(root);
                return true;

            case "breakpointToggleRequested":
                if (root.TryGetProperty("line", out var breakpointLine) && breakpointLine.TryGetInt32(out var toggled))
                {
                    BreakpointToggleRequested?.Invoke(toggled);
                }

                return true;

            case "surfaceFocused":
                SurfaceFocused?.Invoke();
                return true;

            case "pageError":
                /*
                 * The page telling the host it is dying, from boot.js, which runs before the
                 * bundle and therefore before anything that could fail to run.
                 *
                 * Kept as the FIRST one. A bundle that throws on load throws once and then
                 * produces a cascade of consequences, and the consequences are the easy part
                 * to find. Recorded on the surface rather than raised as an event because the
                 * one caller is a diagnostic that has to be able to read it long afterwards.
                 */
                if (root.TryGetProperty("text", out var errorText) && errorText.GetString() is { Length: > 0 } said)
                {
                    // Logged in every configuration. A page that threw is worth a line in a
                    // Release log too, where there is no door to ask afterwards.
                    Log.Warn($"page: {said}");
                    FirstPageError ??= said;
                }

                return true;

            case "trace":
                // The page's own words, in the only log support can read.
                if (root.TryGetProperty("text", out var trace) && trace.GetString() is { Length: > 0 } traced)
                {
                    Log.Info($"page: {traced}");
                }

                return true;

            default:
                return false;
        }
    }

    /// <summary>One page edit: the shadow rebuilt from its ranges, the engine told, the write and
    /// the analysis armed. Timed by its caller for the perf route.</summary>
    private void HandleContentChanged(JsonElement root)
    {
        // The message names the document it edits (decision 12); the active one
        // stands in only for a page too old to say, which no shipped pairing is.
        var editedDoc = root.TryGetProperty("moduleName", out var editedName)
            && editedName.GetString() is { Length: > 0 } editedModule
            ? (_docs.TryGetValue(
                DocKey(
                    editedModule,
                    root.TryGetProperty("project", out var editedProject) ? editedProject.GetString() : null
                ),
                out var addressed
            )
                ? addressed
                : null)
            : ActiveDoc;

        if (editedDoc is not null)
        {
            // The changes ARE the message: the shadow is rebuilt by applying them,
            // for every module at every size. Small modules shipped their whole
            // text for years and this branch preferred that copy, which quietly
            // inverted the coverage - the rebuild, the path whose drift would
            // corrupt the write-back, ran only above 64,000 characters, where
            // nothing tested it (the audit's C14, measured 2026-08-12: the whole-
            // text copy also cost more than the rebuild it bypassed). Now every
            // keystroke exercises the one path, the parity suites watch it
            // continuously, and fullLength below stays as the tripwire.
            // MADE AGAINST WHICH TEXT. The page stamps an edit with the number of the
            // last text this side sent it. An older number is an edit typed while a
            // sync was on its way: its ranges are offsets into text the shadow has
            // since replaced, and applying them anyway is how characters went missing
            // and others shifted, in the shadow and in the engine's mirror (#105). The
            // page adopts the sync on arrival, which discards that typing on its side
            // too, so dropping the edit here keeps the two the same.
            if (
                root.TryGetProperty("seq", out var seqElement)
                && seqElement.TryGetInt32(out var editSeq)
                && editSeq != editedDoc.Seq
            )
            {
                Log.Warn(
                    $"surface: {editedDoc.Module}: an edit made against text {editSeq} arrived after text {editedDoc.Seq} was sent; dropped"
                );
                return;
            }

            EngineTextEdit[]? parsedEdits = null;
            string? updated = null;

            if (root.TryGetProperty("changes", out var changeSet) && changeSet.ValueKind == JsonValueKind.Array)
            {
                parsedEdits = ParseChanges(editedDoc.Text, changeSet);
                updated = parsedEdits is null ? null : ApplyEdits(editedDoc.Text, parsedEdits);
            }

            if (updated is null)
            {
                // Ranges that do not fit the shadow: it has lost track of the page.
                RequestPageText(editedDoc, "an edit's ranges do not fit this side's copy");
            }

            if (updated is not null)
            {
                // THE TRIPWIRE HEALS. It used to log the divergence and keep the copy
                // it had just proved wrong, which every later edit, write and answer
                // then built on until Excel was restarted (#105). The page's own text
                // replaces it instead, and is what gets written and analysed.
                if (
                    root.TryGetProperty("fullLength", out var lengthElement)
                    && lengthElement.TryGetInt32(out var expectedLength)
                    && updated.Length != expectedLength
                )
                {
                    Log.Error(
                        $"surface: reconstructed {updated.Length} character(s) where the page holds {expectedLength}"
                    );
                    RequestPageText(editedDoc, "the rebuilt copy's length disagrees with the page's");
                    return;
                }

                // Held, not written. Writing a module replaces its changed lines,
                // which resets the project, so doing it per keystroke would reset
                // the project on every keystroke. The edit is written once the
                // developer stops typing, and immediately before anything that has
                // to see it.
                editedDoc.Text = updated;
                editedDoc.Unwritten = true;

                // A change the page has named the source of is not typing, whatever
                // its shape. Formatting a module whose lines are already right except
                // one produces a one-line change with no newline in it, which is
                // exactly what a keystroke produces, and reading it as one armed the
                // hold and took the squiggle off that line until the caret was moved
                // away (2026-08-07). The page marks its formatter's edits because the
                // editor's change event carries no source of its own.
                var typedByHand = !root.TryGetProperty("source", out var madeBy)
                    || madeBy.ValueKind != JsonValueKind.String;
                var typedLine = typedByHand ? SingleLineTypedIn(changeSet) : null;

                // A DOCUMENT UNDER AUTOSAVE IS WRITTEN WHEN THE LINE IS LEFT, as the
                // native editor commits a line, not at every pause in typing. Each
                // write dirties the document and the host saves it on its own thread,
                // to the cloud: a hitch of about a second per pause, and the
                // completion asked for meanwhile waits behind it (#94). Only typing
                // on one line waits; a paste, a format or a fix writes as before.
                if (
                    typedLine is { } heldLine && CommitsOnLineLeave?.Invoke(editedDoc.Module, editedDoc.Project) == true
                )
                {
                    _heldForLineLeave = (DocKey(editedDoc.Module, editedDoc.Project), heldLine);
                }

                else
                {
                    _heldForLineLeave = null;
                    _overlay?.StartWriteTimer(WriteDelayMilliseconds);
                }

                // THE BREAKPOINT RECORD DOES NOT FOLLOW THE TYPING. It used to shift
                // with every edit that added or removed lines, and that is the record
                // of what the EDITOR holds, which moves only when the text is written
                // back - and moves by what the write did, not by what the text looks
                // like: a deleted statement takes its breakpoint with it, and the shift
                // put the dot on the next line instead (#84). The page's own margin
                // decorations ride the edit until the write, and the write-back
                // reconciles the record from the windows it put in.

                // The findings shown must describe this text, not the text as of
                // the last write: a deleted error must go, and it must go soon -
                // where soon costs little, and on the line's own goodbye otherwise.
                _changedSinceLiveAnalysis = true;
                _overlay?.StartAnalyseTimer(
                    updated.Length >= LargeModuleCharacters
                        ? LiveAnalysisDelayLargeMilliseconds
                        : LiveAnalysisDelayMilliseconds
                );

                // The engine mirrors this text and answers requests from its copy,
                // so the change stream continues to it as the same edits the shadow
                // was rebuilt from, ordered ahead of any request about the text it
                // makes. An `updated` here always came from parsedEdits, so the
                // whole-text argument is never needed.
                if (editedDoc.Mirrored)
                {
                    LiveTextPushed?.Invoke(editedDoc.Module, editedDoc.Project, null, parsedEdits, updated.Length);
                }

                else
                {
                    // The first edit sends the whole text: the engine applies ranges
                    // only onto a mirror, never onto the workbook's text as its last
                    // pass read it, which can be behind this copy.
                    editedDoc.Mirrored = true;
                    LiveTextPushed?.Invoke(editedDoc.Module, editedDoc.Project, updated, null, null);
                }

                if (typedLine is { } singleTypedLine)
                {
                    LineTyped?.Invoke(singleTypedLine);
                }
            }
        }
    }

    /// <summary>
    /// Converts the page's change ranges to offsets, computed once against the text the ranges
    /// describe. The ranges arrive bottom-up, and stay in that order. Null when a range is
    /// malformed, and the caller keeps the text it has rather than guessing.
    /// </summary>
    private static EngineTextEdit[]? ParseChanges(string text, JsonElement changes)
    {
        var count = changes.GetArrayLength();

        if (count == 0)
        {
            return [];
        }

        // Almost every keystroke delivers a single change; compute its offsets in one forward scan
        // without allocating a full LineStarts int[] (which hits LOH on huge modules).
        var lineStarts = count > 1 ? TextPositions.LineStarts(text) : null;
        var edits = new EngineTextEdit[count];
        var index = 0;

        foreach (var change in changes.EnumerateArray())
        {
            if (
                !change.TryGetProperty("startLine", out var startLineElement)
                || !startLineElement.TryGetInt32(out var startLine)
                || !change.TryGetProperty("startColumn", out var startColumnElement)
                || !startColumnElement.TryGetInt32(out var startColumn)
                || !change.TryGetProperty("endLine", out var endLineElement)
                || !endLineElement.TryGetInt32(out var endLine)
                || !change.TryGetProperty("endColumn", out var endColumnElement)
                || !endColumnElement.TryGetInt32(out var endColumn)
                || !change.TryGetProperty("text", out var replacement)
                || replacement.GetString() is not { } inserted
            )
            {
                return null;
            }

            if (lineStarts is not null)
            {
                edits[index++] = new EngineTextEdit(
                    TextPositions.ToOffset(lineStarts, startLine, startColumn),
                    TextPositions.ToOffset(lineStarts, endLine, endColumn),
                    inserted
                );
            }

            else
            {
                var (startOffset, endOffset) = TextPositions.ToRangeOffsets(
                    text,
                    startLine,
                    startColumn,
                    endLine,
                    endColumn
                );
                edits[index++] = new EngineTextEdit(startOffset, endOffset, inserted);
            }
        }

        return edits;
    }

    /// <summary>
    /// The one line a change event typed on, or null when it is anything else: a newline, a
    /// paste across lines, a multi-cursor edit. Only plain typing begins the active-line hold,
    /// because everything else is precisely the "leaving the line" a hold ends on.
    /// </summary>
    private static int? SingleLineTypedIn(JsonElement changes)
    {
        if (changes.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        int? line = null;

        foreach (var change in changes.EnumerateArray())
        {
            if (
                !change.TryGetProperty("startLine", out var startLineElement)
                || !startLineElement.TryGetInt32(out var startLine)
                || !change.TryGetProperty("endLine", out var endLineElement)
                || !endLineElement.TryGetInt32(out var endLine)
                || startLine != endLine
                || (line is { } known && known != startLine)
                || !change.TryGetProperty("text", out var replacement)
                || replacement.GetString() is not { } inserted
                || inserted.Contains('\n', StringComparison.Ordinal)
                || inserted.Contains('\r', StringComparison.Ordinal)
            )
            {
                return null;
            }

            line = startLine;
        }

        return line;
    }

    /// <summary>
    /// Applies bottom-up edits, through Core's own implementation so the arithmetic has unit
    /// tests. It is pure string work with a real answer, which is exactly the kind of thing that
    /// should not be sitting in a file that needs a host to exercise it.
    /// </summary>
    private static string? ApplyEdits(string text, EngineTextEdit[] edits) => Core.Editor.TextEdits.Apply(text, edits);

    private void OnNavigate(JsonElement message)
    {
        if (!message.TryGetProperty("module", out var module) || module.GetString() is not { Length: > 0 } component)
        {
            return;
        }

        var line = message.TryGetProperty("line", out var lineValue) && lineValue.TryGetInt32(out var l) ? l : 1;
        var column = message.TryGetProperty("column", out var columnValue) && columnValue.TryGetInt32(out var c)
            ? c
            : 1;
        var project = message.TryGetProperty("project", out var projectValue) ? projectValue.GetString() : null;

        NavigateRequested?.Invoke(component, line, column, project);
    }

    /// <summary>
    /// The bundle stamp the page reported when it booted, kept for the xlide api's doctor
    /// route. A page and a shim built at different times is the commonest cause of "my fix
    /// is not in the log", and the only cure is being able to ask.
    /// </summary>
    internal string? PageBuildStamp { get; private set; }

    /// <summary>
    /// The first thing the page reported going wrong, pushed from boot.js.
    ///
    /// The counterpart to the stamp above and the reason doctor can name a cause. A page that
    /// throws while its modules initialise never reports a stamp; boot.js runs before those
    /// modules and says why, so the two together turn "the page did not boot" into "the page did
    /// not boot BECAUSE".
    /// </summary>
    internal string? FirstPageError { get; private set; }

    /// <summary>
    /// Renders what the page reported about its own start-up, so the cost of putting a surface over
    /// a pane is a measured number in the log rather than an impression.
    /// </summary>
    private static string DescribeTimings(JsonElement message)
    {
        if (!message.TryGetProperty("timings", out var timings) || timings.ValueKind != JsonValueKind.Object)
        {
            return string.Empty;
        }

        var script = timings.TryGetProperty("scriptMs", out var s) && s.TryGetInt32(out var scriptMs) ? scriptMs : -1;
        var create = timings.TryGetProperty("createMs", out var c) && c.TryGetInt32(out var createMs) ? createMs : -1;
        var total = timings.TryGetProperty("totalMs", out var t) && t.TryGetInt32(out var totalMs) ? totalMs : -1;
        var build = timings.TryGetProperty("build", out var b) ? b.GetString() : null;

        // The split that decides where start-up work goes: fetch is the host serving bytes,
        // bundle-minus-fetch is the browser compiling them, and transfer 0 is the cache.
        var detail = string.Empty;

        if (timings.TryGetProperty("fetchMs", out var f) && f.TryGetInt32(out var fetchMs))
        {
            var transfer = timings.TryGetProperty("transferBytes", out var tr) && tr.TryGetInt32(out var bytes)
                ? bytes
                : -1;
            var html = timings.TryGetProperty("htmlMs", out var h) && h.TryGetInt32(out var htmlMs) ? htmlMs : -1;
            var request = timings.TryGetProperty("requestStartMs", out var rq) && rq.TryGetInt32(out var requestMs)
                ? requestMs
                : -1;
            detail = $", html {html}ms, request {request}ms, fetch {fetchMs}ms"
                + $", compile+run {(script >= 0 ? script - fetchMs : -1)}ms"
                + $", transfer {(transfer == 0 ? "cache" : $"{transfer} bytes")}";
        }

        return $" in {total}ms (bundle {script}ms, editor {create}ms{detail}{(build is null ? string.Empty : $", build {build}")})";
    }

    private void Post(string json)
    {
        try
        {
            // Traffic out. The type sits at the front of every payload this side writes, so the
            // first stretch of the text names it without parsing.
            if (Log.VerboseEnabled)
            {
                var head = json.Length <= 48 ? json : json[..48];
                Log.Verbose($"page <- {head}..., {json.Length} chars");
            }

            _browser?.PostMessage(json);
        }

        catch (Exception ex)
        {
            Log.Error("editor surface: a message could not be sent", ex);
        }
    }

    public void Dispose()
    {
        _browser?.Dispose();
        _browser = null;

        _overlay?.Dispose();
        _overlay = null;

        _docs.Clear();
        _activeKey = null;
        _heldForLineLeave = null;
        _loaded = false;
        PowerQueryModalStateChanged?.Invoke(false);
        PowerQueryDirtyStateChanged?.Invoke(false);
        _pending.Clear();
        _pendingOrder.Clear();
    }
}
