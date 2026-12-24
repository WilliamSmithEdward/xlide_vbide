using System.Text.Json;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.WebView;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// The modern editing surface, positioned over a code pane.
///
/// The native pane underneath is never removed. It remains the text of record, the compile target,
/// and what the debugger drives, so everything the host does keeps working. It is simply not what
/// the developer looks at.
///
/// Placement follows the pane rather than being set once. Panes are document children of the
/// editor: they move, resize, and restack whenever the user rearranges anything, and a surface that
/// sampled a rectangle at creation would drift away from the pane within seconds.
/// </summary>
internal sealed partial class EditorSurface : IDisposable
{
    private void OnMessage(string payload)
    {
        try
        {
            using var document = JsonDocument.Parse(payload);

            if (
                document.RootElement.ValueKind != JsonValueKind.Object
                || !document.RootElement.TryGetProperty("type", out var type)
                || type.ValueKind != JsonValueKind.String
            )
            {
                return;
            }

            // Traffic in, one line per message. Bursts of identical shapes collapse in the log;
            // the payload length keeps two different edits from reading as a repeat.
            Log.Verbose($"page -> {type.GetString()}, {payload.Length} chars");

            switch (type.GetString())
            {
                case "resetAllSettings":
                    ResetAllSettingsRequested?.Invoke();
                    break;

                case "hotkeyRecording":
                    if (
                        document.RootElement.TryGetProperty("active", out var recordingValue)
                        && recordingValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                    )
                    {
                        HotkeyRecordingChanged?.Invoke(recordingValue.GetBoolean());
                    }

                    break;

                case "uiStateChanged":
                    if (
                        document.RootElement.TryGetProperty("key", out var stateKey)
                        && stateKey.ValueKind == JsonValueKind.String
                        && stateKey.GetString() is "paneLayout"
                            or "sourceControl"
                            or "editorGroups"
                            or "snippets"
                            or "referencesDialog"
                            && document.RootElement.TryGetProperty("value", out var stateValue)
                            && stateValue.ValueKind == JsonValueKind.String
                            && stateValue.GetString() is { Length: <= 65536 } jsonState
                    )
                    {
                        using var checkedState = JsonDocument.Parse(jsonState);

                        if (checkedState.RootElement.ValueKind == JsonValueKind.Object)
                            UiStateChangeRequested?.Invoke(stateKey.GetString()!, jsonState);
                    }

                    break;

                case "themeShown":
                    if (
                        document.RootElement.TryGetProperty("light", out var lightValue)
                        && lightValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                    )
                    {
                        // The name too, since #265: "light", "dark" or a color theme's id.
                        var named = document.RootElement.TryGetProperty("theme", out var nameValue)
                            && nameValue.ValueKind == JsonValueKind.String
                            ? nameValue.GetString()
                            : null;
                        var ground = document.RootElement.TryGetProperty("ground", out var groundValue)
                            && groundValue.ValueKind == JsonValueKind.String
                            ? groundValue.GetString()
                            : null;
                        ThemeShown?.Invoke(lightValue.GetBoolean(), named, ground);
                    }

                    break;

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
                    Log.Info($"editor surface: ready{DescribeTimings(document.RootElement)}");
                    PageBuildStamp = document.RootElement.TryGetProperty("timings", out var readyTimings)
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
                    break;

                case "selectionChanged":
                    if (
                        document.RootElement.TryGetProperty("startLine", out var line)
                        && line.TryGetInt32(out var caretLine)
                    )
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
                        CaretColumn = document.RootElement.TryGetProperty("startColumn", out var column)
                            && column.TryGetInt32(out var caretColumn)
                            ? caretColumn
                            : 1;
                        CaretEndLine = document.RootElement.TryGetProperty("endLine", out var endLineProp)
                            && endLineProp.TryGetInt32(out var endLine)
                            && endLine >= 1
                            ? endLine
                            : CaretLine;
                        CaretEndColumn = document.RootElement.TryGetProperty("endColumn", out var endColProp)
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

                    break;

                case "contentChanged":
                    {
                        var editTimer = System.Diagnostics.Stopwatch.StartNew();

                        try
                        {
                            HandleContentChanged(document);
                        }

                        finally
                        {
                            Diagnostics.PerfCounters.Edit(editTimer.Elapsed.Ticks / 10);
                        }

                        break;
                    }

                case "documentText":
                    {
                        // The page's whole text, asked for when the shadow lost track of it. Taken
                        // only for the text this side last sent: an answer from before a later sync
                        // describes a model the page has replaced since, and a fresh ask follows that.
                        if (
                            document.RootElement.TryGetProperty("moduleName", out var resentName)
                            && resentName.GetString() is { Length: > 0 } resentModule
                            && _docs.TryGetValue(
                                DocKey(
                                    resentModule,
                                    document.RootElement.TryGetProperty("project", out var resentProject)
                                        ? resentProject.GetString()
                                        : null
                                ),
                                out var resentDoc
                            )
                            && document.RootElement.TryGetProperty("text", out var resentText)
                            && resentText.GetString() is { } pageText
                            && document.RootElement.TryGetProperty("seq", out var resentSeq)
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

                        break;
                    }

                case "activateModule":
                    if (
                        document.RootElement.TryGetProperty("moduleName", out var requested)
                        && requested.GetString() is { Length: > 0 } name
                    )
                    {
                        var requestedProject = document.RootElement.TryGetProperty("project", out var wanted)
                            ? wanted.GetString()
                            : null;
                        var requestedFace = document.RootElement.TryGetProperty("face", out var facing)
                            ? facing.GetString()
                            : null;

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
                            document.RootElement.TryGetProperty("answering", out var answering)
                            && answering.TryGetInt64(out var answered)
                            && answered < _modulesRevision
                        )
                        {
                            Log.Info(
                                $"surface: activate {name} was the page's answer to tab list {answered}, "
                                    + $"and list {_modulesRevision} has gone out since; left alone"
                            );
                            break;
                        }

                        Log.Info(
                            $"surface: activate {name} requested"
                                + (requestedProject is null ? string.Empty : $" in {requestedProject}")
                                + (requestedFace is null ? string.Empty : $" ({requestedFace})")
                        );
                        ModuleRequested?.Invoke(name, requestedProject, requestedFace);
                    }

                    break;

                case "navigate":
                    OnNavigate(document.RootElement);
                    break;

                case "breakpointToggleRequested":
                    if (
                        document.RootElement.TryGetProperty("line", out var breakpointLine)
                        && breakpointLine.TryGetInt32(out var toggled)
                    )
                    {
                        BreakpointToggleRequested?.Invoke(toggled);
                    }

                    break;

                case "panel":
                    if (
                        document.RootElement.TryGetProperty("name", out var panel)
                        && panel.GetString() is { Length: > 0 } panelName
                    )
                    {
                        var open = !document.RootElement.TryGetProperty("open", out var isOpen)
                            || isOpen.ValueKind != JsonValueKind.False;

                        PanelChanged?.Invoke(panelName, open);
                    }

                    break;

                case "evaluate":
                    if (
                        document.RootElement.TryGetProperty("text", out var expression)
                        && expression.GetString() is { Length: > 0 } entered
                    )
                    {
                        EvaluateRequested?.Invoke(entered);
                    }

                    break;

                case "openExternal":
                    if (
                        document.RootElement.TryGetProperty("url", out var address)
                        && address.GetString() is { Length: > 0 } addressAsked
                    )
                    {
                        ExternalOpenRequested?.Invoke(addressAsked);
                    }

                    break;

                case "update":
                    if (
                        document.RootElement.TryGetProperty("action", out var updateAction)
                        && updateAction.GetString() is { Length: > 0 } updateAsked
                    )
                    {
                        UpdateActionRequested?.Invoke(updateAsked);
                    }

                    break;

                case "requestDocument":
                    if (
                        document.RootElement.TryGetProperty("module", out var documentName)
                        && documentName.GetString() is { Length: > 0 } documentAsked
                    )
                    {
                        DocumentRequested?.Invoke(
                            documentAsked,
                            document.RootElement.TryGetProperty("project", out var documentOwner)
                                ? documentOwner.GetString()
                                : null
                        );
                    }

                    break;

                case "requestFormMarkup":
                    if (
                        document.RootElement.TryGetProperty("module", out var markupModule)
                        && markupModule.GetString() is { Length: > 0 } markupAsked
                    )
                    {
                        FormMarkupRequested?.Invoke(
                            markupAsked,
                            document.RootElement.TryGetProperty("project", out var markupOwner)
                                ? markupOwner.GetString()
                                : null
                        );
                    }

                    break;

                case "requestFormMarkupVocabulary":
                    if (
                        document.RootElement.TryGetProperty("module", out var vocabularyModule)
                        && vocabularyModule.GetString() is { Length: > 0 } vocabularyAsked
                    )
                    {
                        FormMarkupVocabularyRequested?.Invoke(
                            vocabularyAsked,
                            document.RootElement.TryGetProperty("project", out var vocabularyOwner)
                                ? vocabularyOwner.GetString()
                                : null
                        );
                    }

                    break;

                case "lintFormMarkup":
                    if (
                        document.RootElement.TryGetProperty("module", out var lintModule)
                        && lintModule.GetString() is { Length: > 0 } lintAsked
                        && document.RootElement.TryGetProperty("markup", out var lintBody)
                        && lintBody.GetString() is { } lintText
                    )
                    {
                        FormMarkupLintRequested?.Invoke(
                            lintAsked,
                            document.RootElement.TryGetProperty("project", out var lintOwner)
                                ? lintOwner.GetString()
                                : null,
                            lintText
                        );
                    }

                    break;

                case "applyFormMarkup":
                    if (
                        document.RootElement.TryGetProperty("module", out var applyModule)
                        && applyModule.GetString() is { Length: > 0 } applyAsked
                        && document.RootElement.TryGetProperty("markup", out var applyBody)
                        && applyBody.GetString() is { } applyText
                    )
                    {
                        FormMarkupApplyRequested?.Invoke(
                            applyAsked,
                            document.RootElement.TryGetProperty("project", out var applyOwner)
                                ? applyOwner.GetString()
                                : null,
                            applyText
                        );
                    }

                    break;

                case "testsAction":
                    if (
                        document.RootElement.TryGetProperty("action", out var testsVerb)
                        && testsVerb.GetString() is { Length: > 0 } testsAsked
                    )
                    {
                        TestsActionRequested?.Invoke(
                            testsAsked,
                            document.RootElement.TryGetProperty("test", out var testsTarget)
                                ? testsTarget.GetString()
                                : null,
                            document.RootElement.TryGetProperty("file", out var testsFile)
                                ? testsFile.GetString()
                                : null,
                            document.RootElement.TryGetProperty("tags", out var testsTags)
                                ? testsTags.GetString()
                                : null,
                            document.RootElement.TryGetProperty("outcomes", out var testsOutcomes)
                                ? testsOutcomes.GetString()
                                : null
                        );
                    }

                    break;

                case "requestTags":
                    TagsRequested?.Invoke(
                        document.RootElement.TryGetProperty("refresh", out var tagsRefresh)
                            && tagsRefresh.ValueKind == JsonValueKind.True
                    );
                    break;

                case "designerEventStub":
                    if (
                        document.RootElement.TryGetProperty("module", out var stubModule)
                        && stubModule.GetString() is { Length: > 0 } stubAsked
                    )
                    {
                        DesignerEventStubRequested?.Invoke(
                            stubAsked,
                            document.RootElement.TryGetProperty("project", out var stubOwner)
                                ? stubOwner.GetString()
                                : null,
                            document.RootElement.TryGetProperty("control", out var stubControl)
                                ? stubControl.GetString()
                                : null
                        );
                    }

                    break;

                case "designerZOrder":
                    if (
                        document.RootElement.TryGetProperty("module", out var zModule)
                        && zModule.GetString() is { Length: > 0 } zAsked
                        && document.RootElement.TryGetProperty("control", out var zControl)
                        && zControl.GetString() is { Length: > 0 } zNamed
                    )
                    {
                        DesignerZOrderRequested?.Invoke(
                            zAsked,
                            document.RootElement.TryGetProperty("project", out var zOwner) ? zOwner.GetString() : null,
                            zNamed,
                            document.RootElement.TryGetProperty("front", out var zFront)
                                && zFront.ValueKind == JsonValueKind.True
                        );
                    }

                    break;

                case "designerSetProperty":
                    if (
                        document.RootElement.TryGetProperty("module", out var setModule)
                        && setModule.GetString() is { Length: > 0 } setAsked
                        && document.RootElement.TryGetProperty("control", out var setControl)
                        && setControl.GetString() is { Length: > 0 } setNamed
                        && document.RootElement.TryGetProperty("property", out var setWhich)
                        && setWhich.GetString() is { Length: > 0 } setProperty
                        && document.RootElement.TryGetProperty("value", out var setTo)
                        && setTo.GetString() is { } setValue
                    )
                    {
                        DesignerSetPropertyRequested?.Invoke(
                            setAsked,
                            document.RootElement.TryGetProperty("project", out var setOwner)
                                ? setOwner.GetString()
                                : null,
                            setNamed,
                            setProperty,
                            setValue
                        );
                    }

                    break;

                case "designerSelection":
                    if (
                        document.RootElement.TryGetProperty("module", out var selModule)
                        && selModule.GetString() is { Length: > 0 } selAsked
                    )
                    {
                        DesignerSelectionRequested?.Invoke(
                            selAsked,
                            document.RootElement.TryGetProperty("project", out var selOwner)
                                ? selOwner.GetString()
                                : null,
                            document.RootElement.TryGetProperty("control", out var selControl)
                                ? selControl.GetString()
                                : null
                        );
                    }

                    break;

                case "command":
                    if (
                        document.RootElement.TryGetProperty("name", out var command)
                        && command.GetString() is { Length: > 0 } commandName
                    )
                    {
                        CommandRequested?.Invoke(
                            commandName,
                            document.RootElement.TryGetProperty("project", out var commandProject)
                                ? commandProject.GetString()
                                : null
                        );
                    }

                    break;

                case "menu":
                    if (PathOf(document.RootElement) is { } menuPath)
                    {
                        MenuRequested?.Invoke(menuPath);
                    }

                    break;

                case "menuExecute":
                    // An empty path names the bar itself, which can be asked about but not run.
                    if (PathOf(document.RootElement) is { Length: > 0 } executePath)
                    {
                        MenuExecuteRequested?.Invoke(executePath);
                    }

                    break;

                case "selectComponent":
                    if (
                        document.RootElement.TryGetProperty("name", out var selected)
                        && selected.GetString() is { Length: > 0 } selectedName
                    )
                    {
                        // The project too: two workbooks each hold a Sheet1.
                        var selectedIn = document.RootElement.TryGetProperty("project", out var selectedProject)
                            && selectedProject.ValueKind == JsonValueKind.String
                            ? selectedProject.GetString()
                            : null;
                        ComponentSelected?.Invoke(selectedName, selectedIn);
                    }

                    break;

                case "closeModule":
                    if (
                        document.RootElement.TryGetProperty("name", out var closing)
                        && closing.GetString() is { Length: > 0 } closingName
                    )
                    {
                        var closingProject = document.RootElement.TryGetProperty("project", out var closingOwner)
                            ? closingOwner.GetString()
                            : null;
                        var closingAction = document.RootElement.TryGetProperty("action", out var closingChoice)
                            ? closingChoice.GetString()
                            : null;
                        var closingFace = document.RootElement.TryGetProperty("face", out var closingFacing)
                            ? closingFacing.GetString()
                            : null;
                        ModuleCloseRequested?.Invoke(closingName, closingProject, closingAction, closingFace);
                    }

                    break;

                case "updateSettings":
                    {
                        // AN ABSENT FIELD MEANS UNCHANGED, not default. Every one of these used to
                        // fall back to the shipped value, so a page that posted five of the six
                        // settings did not leave the sixth alone - it overwrote it. That is exactly
                        // what happened to syncEngine, which the page's own updateSettings never
                        // included: changing the indent size reset the developer's chosen planner.
                        // The xlide api's settings route already worked this way.
                        var held = _settingsAsSent;

                        var layout = document.RootElement.TryGetProperty("blockLayout", out var layoutValue)
                            ? layoutValue.GetString() ?? held.BlockLayout
                            : held.BlockLayout;
                        var continueComment = document.RootElement.TryGetProperty(
                            "continueCommentOnNewline",
                            out var continueValue
                        )
                            ? continueValue.ValueKind is not JsonValueKind.False
                            : held.ContinueCommentOnNewline;
                        var mirrorSpacing = document.RootElement.TryGetProperty(
                            "mirrorCommentSpacing",
                            out var mirrorValue
                        )
                            ? mirrorValue.ValueKind is not JsonValueKind.False
                            : held.MirrorCommentSpacing;
                        var seedExplicit = document.RootElement.TryGetProperty(
                            "insertOptionExplicit",
                            out var seedValue
                        )
                            ? seedValue.ValueKind is not JsonValueKind.False
                            : held.InsertOptionExplicit;
                        var treeFollows = document.RootElement.TryGetProperty("treeFollowsEditor", out var treeValue)
                            ? treeValue.ValueKind is not JsonValueKind.False
                            : held.TreeFollowsEditor;
                        var indentSize = document.RootElement.TryGetProperty("formatIndentSize", out var indentValue)
                            && indentValue.TryGetInt32(out var asked)
                            ? asked
                            : held.FormatIndentSize;
                        var syncEngine = document.RootElement.TryGetProperty("syncEngine", out var engineValue)
                            && engineValue.ValueKind == JsonValueKind.String
                            ? engineValue.GetString() ?? held.SyncEngine
                            : held.SyncEngine;
                        var snapMode = document.RootElement.TryGetProperty("designerSnap", out var snapValue)
                            && snapValue.ValueKind == JsonValueKind.String
                            ? snapValue.GetString() ?? held.DesignerSnap
                            : held.DesignerSnap;
                        var gridSize = document.RootElement.TryGetProperty("designerGridSize", out var gridValue)
                            && gridValue.TryGetInt32(out var gridAsked)
                            ? gridAsked
                            : held.DesignerGridSize;
                        var explorerView = document.RootElement.TryGetProperty("explorerView", out var viewValue)
                            && viewValue.ValueKind == JsonValueKind.String
                            ? viewValue.GetString() ?? held.ExplorerView
                            : held.ExplorerView;
                        var explorerSort = document.RootElement.TryGetProperty("explorerSort", out var sortValue)
                            && sortValue.ValueKind == JsonValueKind.String
                            ? sortValue.GetString() ?? held.ExplorerSort
                            : held.ExplorerSort;
                        var applyOnSave = document.RootElement.TryGetProperty(
                            "applyAttributesOnSave",
                            out var applyValue
                        )
                            ? applyValue.ValueKind is not JsonValueKind.False
                            : held.ApplyAttributesOnSave;
                        var theme = document.RootElement.TryGetProperty("theme", out var themeValue)
                            && themeValue.ValueKind == JsonValueKind.String
                            ? themeValue.GetString() ?? held.Theme
                            : held.Theme;
                        var checkForUpdates = document.RootElement.TryGetProperty(
                            "updateCheckOnStart",
                            out var checkValue
                        )
                            ? checkValue.ValueKind is not JsonValueKind.False
                            : held.UpdateCheckOnStart;
                        var codeLens = document.RootElement.TryGetProperty("codeLens", out var lensValue)
                            ? lensValue.ValueKind is not JsonValueKind.False
                            : held.CodeLens;
                        // Only an outright true turns it on: the mode takes every plain key.
                        var vimMode = document.RootElement.TryGetProperty("vimMode", out var vimValue)
                            ? vimValue.ValueKind is JsonValueKind.True
                            : held.VimMode;
                        var editorFontFamily = document.RootElement.TryGetProperty(
                            "editorFontFamily",
                            out var fontFamilyValue
                        )
                            && fontFamilyValue.ValueKind == JsonValueKind.String
                            ? fontFamilyValue.GetString() ?? held.EditorFontFamily
                            : held.EditorFontFamily;
                        var editorZoom = document.RootElement.TryGetProperty("editorZoom", out var zoomValue)
                            && zoomValue.TryGetInt32(out var zoomAsked)
                            ? zoomAsked
                            : held.EditorZoom;
                        var uiFontSize = document.RootElement.TryGetProperty("uiFontSize", out var uiSizeValue)
                            && uiSizeValue.TryGetInt32(out var uiSizeAsked)
                            ? uiSizeAsked
                            : held.UiFontSize;
                        var toolPaneFontSize = document.RootElement.TryGetProperty(
                            "toolPaneFontSize",
                            out var toolPaneSizeValue
                        )
                            && toolPaneSizeValue.TryGetInt32(out var toolPaneSizeAsked)
                            ? toolPaneSizeAsked
                            : held.ToolPaneFontSize;
                        var minimap = document.RootElement.TryGetProperty("minimap", out var minimapValue)
                            ? minimapValue.ValueKind is not JsonValueKind.False
                            : held.Minimap;
                        var outlineAutoExpand = document.RootElement.TryGetProperty(
                            "outlineAutoExpand",
                            out var outlineExpandValue
                        )
                            ? outlineExpandValue.ValueKind is not JsonValueKind.False
                            : held.OutlineAutoExpand;
                        var language = document.RootElement.TryGetProperty("language", out var languageValue)
                            && languageValue.ValueKind == JsonValueKind.String
                            ? languageValue.GetString() ?? held.Language
                            : held.Language;
                        var languageWelcomeDismissed = document.RootElement.TryGetProperty(
                            "languageWelcomeDismissed",
                            out var welcomeValue
                        )
                            ? welcomeValue.ValueKind is JsonValueKind.True
                            : held.LanguageWelcomeDismissed;
                        var ignoredProjects = held.IgnoredProjects;

                        if (
                            document.RootElement.TryGetProperty("ignoredProjects", out var ignoredValue)
                            && ignoredValue.ValueKind == JsonValueKind.Array
                        )
                        {
                            ignoredProjects = [];

                            foreach (var item in ignoredValue.EnumerateArray())
                            {
                                if (item.ValueKind == JsonValueKind.String && item.GetString() is { Length: > 0 } entry)
                                {
                                    ignoredProjects.Add(entry);
                                }
                            }
                        }

                        var toolbarPinnedCommands = held.ToolbarPinnedCommands;

                        if (
                            document.RootElement.TryGetProperty("toolbarPinnedCommands", out var pinnedValue)
                            && pinnedValue.ValueKind == JsonValueKind.Array
                        )
                        {
                            toolbarPinnedCommands = [];

                            foreach (var item in pinnedValue.EnumerateArray())
                            {
                                if (item.ValueKind == JsonValueKind.String && item.GetString() is { Length: > 0 } entry)
                                {
                                    toolbarPinnedCommands.Add(entry);
                                }
                            }
                        }

                        var editorKeybindings = held.EditorKeybindings;

                        if (
                            document.RootElement.TryGetProperty("editorKeybindings", out var keybindingsValue)
                            && keybindingsValue.ValueKind == JsonValueKind.Object
                        )
                        {
                            editorKeybindings = new(StringComparer.Ordinal);

                            foreach (var prop in keybindingsValue.EnumerateObject())
                            {
                                if (prop.Value.ValueKind == JsonValueKind.String)
                                {
                                    editorKeybindings[prop.Name] = prop.Value.GetString() ?? string.Empty;
                                }
                            }
                        }

                        var indentGuideStyle = document.RootElement.TryGetProperty(
                            "indentGuideStyle",
                            out var indentGuideValue
                        )
                            && indentGuideValue.ValueKind == JsonValueKind.String
                            ? indentGuideValue.GetString() ?? held.IndentGuideStyle
                            : held.IndentGuideStyle;
                        var explorerHideProblemBadges = document.RootElement.TryGetProperty(
                            "explorerHideProblemBadges",
                            out var hideBadgesValue
                        )
                            && hideBadgesValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? hideBadgesValue.GetBoolean()
                            : held.ExplorerHideProblemBadges;
                        var hasPinPersonal = document.RootElement.TryGetProperty(
                            "explorerPinPersonalToBottom",
                            out var pinPersonalValue
                        )
                            && pinPersonalValue.ValueKind is JsonValueKind.True or JsonValueKind.False;
                        var explorerPinPersonalToBottom = hasPinPersonal
                            ? pinPersonalValue.GetBoolean()
                            : held.ExplorerPinPersonalToBottom;
                        var explorerPersonalWorkbookMode = document.RootElement.TryGetProperty(
                            "explorerPersonalWorkbookMode",
                            out var personalModeValue
                        )
                            && personalModeValue.ValueKind == JsonValueKind.String
                            ? personalModeValue.GetString() ?? held.ExplorerPersonalWorkbookMode
                            : hasPinPersonal
                                ? (explorerPinPersonalToBottom ? "pinToBottom" : "noChange")
                                : held.ExplorerPersonalWorkbookMode;
                        var editorHideTabProblemBadges = document.RootElement.TryGetProperty(
                            "editorHideTabProblemBadges",
                            out var hideTabBadgesValue
                        )
                            && hideTabBadgesValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? hideTabBadgesValue.GetBoolean()
                            : held.EditorHideTabProblemBadges;
                        var immediateFreeEditMode = document.RootElement.TryGetProperty(
                            "immediateFreeEditMode",
                            out var freeEditValue
                        )
                            && freeEditValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? freeEditValue.GetBoolean()
                            : held.ImmediateFreeEditMode;
                        var smartEnterOmitNextVariable = document.RootElement.TryGetProperty(
                            "smartEnterOmitNextVariable",
                            out var omitNextValue
                        )
                            && omitNextValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? omitNextValue.GetBoolean()
                            : held.SmartEnterOmitNextVariable;
                        var smartEnterAutoOnErrorGoto0 = document.RootElement.TryGetProperty(
                            "smartEnterAutoOnErrorGoto0",
                            out var autoGoto0Value
                        )
                            && autoGoto0Value.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? autoGoto0Value.GetBoolean()
                            : held.SmartEnterAutoOnErrorGoto0;
                        var autoAlignAsKeywords = document.RootElement.TryGetProperty(
                            "autoAlignAsKeywords",
                            out var autoAlignAsValue
                        )
                            && autoAlignAsValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? autoAlignAsValue.GetBoolean()
                            : held.AutoAlignAsKeywords;
                        var customThemes = held.CustomThemes;

                        if (
                            document.RootElement.TryGetProperty("customThemes", out var customThemesValue)
                            && customThemesValue.ValueKind == JsonValueKind.Object
                        )
                        {
                            try
                            {
                                customThemes = JsonSerializer.Deserialize(
                                    customThemesValue.GetRawText(),
                                    ProductSettingsContext.Default.DictionaryStringCustomThemeDefinition
                                );
                            }

                            catch (JsonException)
                            {
                                customThemes = held.CustomThemes;
                            }
                        }

                        // FROM THE HELD RECORD, not from a fresh one. `new ProductSettings { ... }`
                        // names eight fields and zeroes the rest, so a page settings change silently
                        // wiped everything the dialog does not carry - the developer's api.enabled
                        // answer, and the analyzer rule overrides the moment they existed. The same
                        // absent-means-unchanged rule as the fields above, applied to the fields the
                        // page has never heard of.
                        SettingsChangeRequested?.Invoke(
                            (held with
                            {
                                BlockLayout = layout,
                                ContinueCommentOnNewline = continueComment,
                                MirrorCommentSpacing = mirrorSpacing,
                                InsertOptionExplicit = seedExplicit,
                                TreeFollowsEditor = treeFollows,
                                FormatIndentSize = indentSize,
                                SyncEngine = syncEngine,
                                DesignerSnap = snapMode,
                                DesignerGridSize = gridSize,
                                ExplorerView = explorerView,
                                ExplorerSort = explorerSort,
                                ApplyAttributesOnSave = applyOnSave,
                                Theme = theme,
                                UpdateCheckOnStart = checkForUpdates,
                                CodeLens = codeLens,
                                VimMode = vimMode,
                                EditorFontFamily = editorFontFamily,
                                EditorZoom = editorZoom,
                                UiFontSize = uiFontSize,
                                ToolPaneFontSize = toolPaneFontSize,
                                Minimap = minimap,
                                IgnoredProjects = ignoredProjects,
                                OutlineAutoExpand = outlineAutoExpand,
                                Language = language,
                                LanguageWelcomeDismissed = languageWelcomeDismissed,
                                ToolbarPinnedCommands = toolbarPinnedCommands,
                                EditorKeybindings = editorKeybindings,
                                IndentGuideStyle = indentGuideStyle,
                                ExplorerHideProblemBadges = explorerHideProblemBadges,
                                ExplorerPinPersonalToBottom = explorerPinPersonalToBottom,
                                ExplorerPersonalWorkbookMode = explorerPersonalWorkbookMode,
                                EditorHideTabProblemBadges = editorHideTabProblemBadges,
                                ImmediateFreeEditMode = immediateFreeEditMode,
                                SmartEnterOmitNextVariable = smartEnterOmitNextVariable,
                                SmartEnterAutoOnErrorGoto0 = smartEnterAutoOnErrorGoto0,
                                AutoAlignAsKeywords = autoAlignAsKeywords,
                                CustomThemes = customThemes
                            }).Normalized()
                        );
                        break;
                    }

                case "insertComponent":
                    if (
                        document.RootElement.TryGetProperty("kind", out var componentKind)
                        && componentKind.TryGetInt32(out var insertKind)
                    )
                    {
                        var targetProject = document.RootElement.TryGetProperty("project", out var projectElement)
                            ? projectElement.GetString()
                            : null;

                        ComponentInsertRequested?.Invoke(insertKind, targetProject);
                    }

                    break;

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
                    if (
                        document.RootElement.TryGetProperty("text", out var errorText)
                        && errorText.GetString() is { Length: > 0 } said
                    )
                    {
                        // Logged in every configuration. A page that threw is worth a line in a
                        // Release log too, where there is no door to ask afterwards.
                        Log.Warn($"page: {said}");
                        FirstPageError ??= said;
                    }

                    break;

                case "hostAction":
                    // A quick fix or a menu item the host performs: `command` names it and
                    // `arguments` carry what it acts on, as strings (a null is a missing one).
                    if (
                        document.RootElement.TryGetProperty("command", out var hostCommand)
                        && hostCommand.GetString() is { Length: > 0 } hostCommandName
                    )
                    {
                        var hostArguments = document.RootElement.TryGetProperty("arguments", out var argumentList)
                            && argumentList.ValueKind == JsonValueKind.Array
                            ? argumentList
                                .EnumerateArray()
                                .Select(one => one.ValueKind == JsonValueKind.String ? one.GetString() : null)
                                .ToArray()
                            : [];
                        HostActionRequested?.Invoke(hostCommandName, hostArguments);
                    }

                    break;

                case "removeComponent":
                    if (
                        document.RootElement.TryGetProperty("name", out var doomedName)
                        && doomedName.GetString() is { Length: > 0 } removing
                    )
                    {
                        var owningProject = document.RootElement.TryGetProperty("project", out var removeFrom)
                            ? removeFrom.GetString()
                            : null;
                        var exportFirst = document.RootElement.TryGetProperty("exportFirst", out var exportFlag)
                            && exportFlag.ValueKind == JsonValueKind.True;

                        ComponentRemoveRequested?.Invoke(removing, owningProject, exportFirst);
                    }

                    break;

                case "exportComponent":
                    if (
                        document.RootElement.TryGetProperty("name", out var exportNameProp)
                        && exportNameProp.GetString() is { Length: > 0 } exportingName
                    )
                    {
                        var exportProject = document.RootElement.TryGetProperty("project", out var exportProjProp)
                            ? exportProjProp.GetString()
                            : null;
                        ComponentExportRequested?.Invoke(exportingName, exportProject);
                    }

                    break;

                case "referenceMap":
                    if (
                        document.RootElement.TryGetProperty("id", out var refMapIdProp)
                        && refMapIdProp.TryGetInt32(out var refMapId)
                    )
                    {
                        var refMapProj = document.RootElement.TryGetProperty("project", out var refMapProjProp)
                            ? refMapProjProp.GetString()
                            : null;
                        ReferenceMapRequested?.Invoke(refMapId, refMapProj);
                    }

                    break;

                case "saveReferenceMap":
                    if (
                        document.RootElement.TryGetProperty("project", out var saveMapProjProp)
                        && saveMapProjProp.GetString() is { Length: > 0 } saveMapProj
                        && document.RootElement.TryGetProperty("ext", out var saveMapExtProp)
                        && saveMapExtProp.GetString() is { Length: > 0 } saveMapExt
                        && document.RootElement.TryGetProperty("content", out var saveMapContentProp)
                        && saveMapContentProp.GetString() is { } saveMapContent
                    )
                    {
                        SaveReferenceMapRequested?.Invoke(saveMapProj, saveMapExt, saveMapContent);
                    }

                    break;

                case "dragProjectReferenceMap":
                    if (
                        document.RootElement.TryGetProperty("project", out var dragMapProjProp)
                        && dragMapProjProp.GetString() is { Length: > 0 } dragMapProj
                    )
                    {
                        ProjectDragReferenceMapRequested?.Invoke(dragMapProj);
                    }

                    break;

                case "copyComponentToProject":
                    if (
                        document.RootElement.TryGetProperty("name", out var copyCompProp)
                        && copyCompProp.GetString() is { Length: > 0 } copyCompName
                        && document.RootElement.TryGetProperty("targetProject", out var copyTargetProp)
                        && copyTargetProp.GetString() is { Length: > 0 } copyTargetProject
                    )
                    {
                        var copySourceProject = document.RootElement.TryGetProperty(
                            "sourceProject",
                            out var copySourceProp
                        )
                            ? copySourceProp.GetString()
                            : null;
                        ComponentCopyToProjectRequested?.Invoke(copyCompName, copySourceProject, copyTargetProject);
                    }

                    break;

                case "dragExportComponent":
                    if (
                        document.RootElement.TryGetProperty("name", out var dragExportProp)
                        && dragExportProp.GetString() is { Length: > 0 } dragExportName
                    )
                    {
                        var dragProject = document.RootElement.TryGetProperty("project", out var dragProjProp)
                            ? dragProjProp.GetString()
                            : null;
                        var dragAsText = document.RootElement.TryGetProperty("asText", out var dragTextFlag)
                            && dragTextFlag.ValueKind == JsonValueKind.True;
                        int? dragLine = document.RootElement.TryGetProperty("line", out var dragLineProp)
                            && dragLineProp.TryGetInt32(out var parsedDragLine)
                            ? parsedDragLine
                            : null;
                        var dragMember = document.RootElement.TryGetProperty("member", out var dragMemberProp)
                            && dragMemberProp.ValueKind == JsonValueKind.String
                            ? dragMemberProp.GetString()
                            : null;
                        ComponentDragExportRequested?.Invoke(
                            dragExportName,
                            dragProject,
                            dragAsText,
                            dragLine,
                            dragMember
                        );
                    }

                    break;

                case "completion":
                    if (
                        document.RootElement.TryGetProperty("id", out var completionId)
                        && completionId.TryGetInt32(out var requestId)
                        && document.RootElement.TryGetProperty("offset", out var caretOffset)
                        && caretOffset.TryGetInt32(out var offset)
                        && offset >= 0
                    )
                    {
                        var triggerCharacter = document.RootElement.TryGetProperty(
                            "triggerCharacter",
                            out var triggerProp
                        )
                            && triggerProp.ValueKind == JsonValueKind.String
                            ? triggerProp.GetString()
                            : null;
                        CompletionRequested?.Invoke(requestId, offset, triggerCharacter);
                    }

                    break;

                case "surfaceFocused":
                    SurfaceFocused?.Invoke();
                    break;

                case "immediateCompletion":
                case "immediateHover":
                case "immediateSignatureHelp":
                    if (
                        document.RootElement.TryGetProperty("id", out var immediateId)
                        && immediateId.TryGetInt32(out var immediateRequestId)
                        && document.RootElement.TryGetProperty("text", out var immediateText)
                        && immediateText.GetString() is { } immediateLine
                        && document.RootElement.TryGetProperty("offset", out var immediateOffsetElement)
                        && immediateOffsetElement.TryGetInt32(out var immediateOffset)
                        && immediateOffset >= 0
                        && immediateOffset <= immediateLine.Length
                    )
                    {
                        var immediateTrigger = document.RootElement.TryGetProperty(
                            "triggerCharacter",
                            out var immediateTriggerProp
                        )
                            && immediateTriggerProp.ValueKind == JsonValueKind.String
                            ? immediateTriggerProp.GetString()
                            : null;
                        ImmediateQuestionAsked?.Invoke(
                            type.GetString() switch
                            {
                                "immediateCompletion" => "completion",
                                "immediateHover" => "hover",
                                _ => "signatureHelp"
                            },
                            immediateRequestId,
                            immediateLine,
                            immediateOffset,
                            immediateTrigger
                        );
                    }

                    break;

                case "hover":
                    if (
                        document.RootElement.TryGetProperty("id", out var hoverId)
                        && hoverId.TryGetInt32(out var hoverRequestId)
                        && document.RootElement.TryGetProperty("offset", out var hoverOffsetElement)
                        && hoverOffsetElement.TryGetInt32(out var hoverOffset)
                        && hoverOffset >= 0
                    )
                    {
                        HoverRequested?.Invoke(hoverRequestId, hoverOffset);
                    }

                    break;

                case "signatureHelp":
                    if (
                        document.RootElement.TryGetProperty("id", out var signatureId)
                        && signatureId.TryGetInt32(out var signatureRequestId)
                        && document.RootElement.TryGetProperty("offset", out var signatureOffsetElement)
                        && signatureOffsetElement.TryGetInt32(out var signatureOffset)
                        && signatureOffset >= 0
                    )
                    {
                        SignatureHelpRequested?.Invoke(signatureRequestId, signatureOffset);
                    }

                    break;

                case "smartEnter":
                    if (
                        document.RootElement.TryGetProperty("id", out var smartEnterId)
                        && smartEnterId.TryGetInt32(out var smartEnterRequestId)
                        && document.RootElement.TryGetProperty("offset", out var smartEnterOffsetElement)
                        && smartEnterOffsetElement.TryGetInt32(out var smartEnterOffset)
                        && smartEnterOffset >= 0
                    )
                    {
                        SmartEnterRequested?.Invoke(smartEnterRequestId, smartEnterOffset);
                    }

                    break;

                case "canonicalCase":
                    if (
                        document.RootElement.TryGetProperty("id", out var caseId)
                        && caseId.TryGetInt32(out var caseRequestId)
                        && document.RootElement.TryGetProperty("start", out var caseStartElement)
                        && caseStartElement.TryGetInt32(out var caseStart)
                        && document.RootElement.TryGetProperty("end", out var caseEndElement)
                        && caseEndElement.TryGetInt32(out var caseEnd)
                        && caseStart >= 0
                        && caseEnd >= caseStart
                    )
                    {
                        var single = document.RootElement.TryGetProperty("single", out var singleElement)
                            && singleElement.ValueKind == JsonValueKind.True;
                        var completeHeader = document.RootElement.TryGetProperty(
                            "completeHeader",
                            out var headerElement
                        )
                            && headerElement.ValueKind == JsonValueKind.True;

                        // THE TEXT THE OFFSETS NAME, not whatever this shadow holds now. The
                        // offsets are the page's; the engine is handed this shadow, which the
                        // page's own changes rebuild - so a request that overtakes the change
                        // carrying them is answered against the previous text, where the same
                        // offsets sit inside other words. That is how a quick fix's
                        // `Option Explicit` came back as `Option Explicit()` with the procedure
                        // header it was inserted above eaten, on a developer's own module
                        // (xlide_vbide#25 and #27, lessons.md 83). The page is ordered to post
                        // the change first; this refuses the answer if it ever does not.
                        var shadowLength = ActiveDoc?.Text?.Length ?? -1;

                        if (
                            document.RootElement.TryGetProperty("fullLength", out var caseLengthElement)
                            && caseLengthElement.TryGetInt32(out var caseFullLength)
                            && caseFullLength != shadowLength
                        )
                        {
                            Log.Info(
                                $"canonicalCase: refused, the page holds {caseFullLength} character(s) where this shadow holds {shadowLength}"
                            );
                            ShowCanonicalCase(caseRequestId, []);
                            break;
                        }

                        CanonicalCaseRequested?.Invoke(caseRequestId, caseStart, caseEnd, single, completeHeader);
                    }

                    break;

                case "analysisRules":
                    if (
                        document.RootElement.TryGetProperty("id", out var rulesId)
                        && rulesId.TryGetInt32(out var rulesRequestId)
                    )
                    {
                        AnalysisRulesRequested?.Invoke(rulesRequestId);
                    }

                    break;

                case "suppressFinding":
                    if (
                        document.RootElement.TryGetProperty("module", out var suppressModuleElement)
                        && suppressModuleElement.GetString() is { Length: > 0 } suppressModule
                        && document.RootElement.TryGetProperty("line", out var suppressLineElement)
                        && suppressLineElement.TryGetInt32(out var suppressLine)
                        && suppressLine >= 1
                        && document.RootElement.TryGetProperty("code", out var suppressCodeElement)
                        && suppressCodeElement.GetString() is { Length: > 0 } suppressCode
                    )
                    {
                        var suppressProject = document.RootElement.TryGetProperty(
                            "project",
                            out var suppressProjectElement
                        )
                            ? suppressProjectElement.GetString()
                            : null;
                        SuppressFindingRequested?.Invoke(suppressModule, suppressProject, suppressLine, suppressCode);
                    }

                    break;

                case "setRuleSeverity":
                    if (
                        document.RootElement.TryGetProperty("code", out var ruleCodeElement)
                        && ruleCodeElement.GetString() is { Length: > 0 } ruleCode
                        && document.RootElement.TryGetProperty("severity", out var ruleSeverityElement)
                        && ruleSeverityElement.GetString() is { Length: > 0 } ruleSeverity
                    )
                    {
                        RuleSeverityChangeRequested?.Invoke(ruleCode, ruleSeverity);
                    }

                    break;

                case "codeAction":
                    if (
                        document.RootElement.TryGetProperty("id", out var fixId)
                        && fixId.TryGetInt32(out var fixRequestId)
                        && document.RootElement.TryGetProperty("start", out var fixStartElement)
                        && fixStartElement.TryGetInt32(out var fixStart)
                        && document.RootElement.TryGetProperty("end", out var fixEndElement)
                        && fixEndElement.TryGetInt32(out var fixEnd)
                        && fixStart >= 0
                        && fixEnd >= fixStart
                    )
                    {
                        var fixModule = document.RootElement.TryGetProperty("module", out var fixModuleElement)
                            && fixModuleElement.ValueKind == JsonValueKind.String
                            ? fixModuleElement.GetString()
                            : null;
                        var fixProject = document.RootElement.TryGetProperty("project", out var fixProjectElement)
                            && fixProjectElement.ValueKind == JsonValueKind.String
                            ? fixProjectElement.GetString()
                            : null;
                        CodeActionsRequested?.Invoke(fixRequestId, fixStart, fixEnd, fixModule, fixProject);
                    }

                    break;

                case "refactorings":
                    if (
                        document.RootElement.TryGetProperty("id", out var refactoringsIdElement)
                        && refactoringsIdElement.TryGetInt32(out var refactoringsRequestId)
                    )
                    {
                        // Checked here, at the boundary, before anything is relayed. A request the
                        // page built wrong is answered at once with no verdicts, which the page
                        // reads as nothing vouched for, rather than left to time out.
                        if (
                            document.RootElement.TryGetProperty("candidates", out var refactoringsCandidatesElement)
                            && Xlide.Vbe.Core.Engine.EngineRefactorCandidate.TryReadAll(
                                refactoringsCandidatesElement,
                                out var refactoringsCandidates
                            )
                        )
                        {
                            RefactoringsRequested?.Invoke(refactoringsRequestId, refactoringsCandidates);
                        }

                        else
                        {
                            Log.Warn("refactorings: the page asked with candidates this boundary will not relay");
                            ShowRefactorings(refactoringsRequestId, []);
                        }
                    }

                    break;

                case "undoRename":
                    if (
                        document.RootElement.TryGetProperty("id", out var undoId)
                        && undoId.TryGetInt32(out var undoRequestId)
                    )
                    {
                        RenameUndoRequested?.Invoke(undoRequestId);
                    }

                    break;

                case "rename":
                    if (
                        document.RootElement.TryGetProperty("id", out var renameId)
                        && renameId.TryGetInt32(out var renameRequestId)
                        && document.RootElement.TryGetProperty("offset", out var renameOffsetElement)
                        && renameOffsetElement.TryGetInt32(out var renameOffset)
                        && renameOffset >= 0
                        && document.RootElement.TryGetProperty("newName", out var newNameElement)
                        && newNameElement.GetString() is { Length: > 0 } renameNewName
                    )
                    {
                        RenameRequested?.Invoke(renameRequestId, renameOffset, renameNewName);
                    }

                    break;

                case "introduceParameter":
                    if (
                        document.RootElement.TryGetProperty("id", out var introduceId)
                        && introduceId.TryGetInt32(out var introduceRequestId)
                        && document.RootElement.TryGetProperty("offset", out var introduceOffsetElement)
                        && introduceOffsetElement.TryGetInt32(out var introduceOffset)
                        && introduceOffset >= 0
                    )
                    {
                        IntroduceParameterRequested?.Invoke(introduceRequestId, introduceOffset);
                    }

                    break;

                case "moveToModule":
                    if (
                        document.RootElement.TryGetProperty("id", out var moveId)
                        && moveId.TryGetInt32(out var moveRequestId)
                        && document.RootElement.TryGetProperty("offset", out var moveOffsetElement)
                        && moveOffsetElement.TryGetInt32(out var moveOffset)
                        && moveOffset >= 0
                        && document.RootElement.TryGetProperty("targetModule", out var moveTargetElement)
                        && moveTargetElement.GetString() is { Length: > 0 } moveTarget
                    )
                    {
                        MoveToModuleRequested?.Invoke(moveRequestId, moveOffset, moveTarget);
                    }

                    break;

                case "inlineVariable":
                    if (
                        document.RootElement.TryGetProperty("id", out var inlineId)
                        && inlineId.TryGetInt32(out var inlineRequestId)
                        && document.RootElement.TryGetProperty("offset", out var inlineOffsetElement)
                        && inlineOffsetElement.TryGetInt32(out var inlineOffset)
                        && inlineOffset >= 0
                    )
                    {
                        InlineVariableRequested?.Invoke(inlineRequestId, inlineOffset);
                    }

                    break;

                case "extractVariable":
                    if (
                        document.RootElement.TryGetProperty("id", out var variableId)
                        && variableId.TryGetInt32(out var variableRequestId)
                        && document.RootElement.TryGetProperty("startOffset", out var variableStartElement)
                        && variableStartElement.TryGetInt32(out var variableStart)
                        && document.RootElement.TryGetProperty("endOffset", out var variableEndElement)
                        && variableEndElement.TryGetInt32(out var variableEnd)
                        && variableStart >= 0
                        && variableEnd > variableStart
                        && document.RootElement.TryGetProperty("newName", out var variableNameElement)
                        && variableNameElement.GetString() is { Length: > 0 } variableName
                    )
                    {
                        ExtractVariableRequested?.Invoke(variableRequestId, variableStart, variableEnd, variableName);
                    }

                    break;

                case "encapsulateField":
                    if (
                        document.RootElement.TryGetProperty("id", out var encapsulateId)
                        && encapsulateId.TryGetInt32(out var encapsulateRequestId)
                        && document.RootElement.TryGetProperty("fieldName", out var encapsulateName)
                        && encapsulateName.GetString() is { Length: > 0 } encapsulateField
                    )
                    {
                        EncapsulateFieldRequested?.Invoke(encapsulateRequestId, encapsulateField);
                    }

                    break;

                case "implementInterface":
                    if (
                        document.RootElement.TryGetProperty("id", out var implementId)
                        && implementId.TryGetInt32(out var implementRequestId)
                    )
                    {
                        var wantedInterface = document.RootElement.TryGetProperty(
                            "interfaceName",
                            out var implementName
                        )
                            ? implementName.GetString()
                            : null;
                        ImplementInterfaceRequested?.Invoke(implementRequestId, wantedInterface);
                    }

                    break;

                case "extractMethod":
                    if (
                        document.RootElement.TryGetProperty("id", out var extractId)
                        && extractId.TryGetInt32(out var extractRequestId)
                        && document.RootElement.TryGetProperty("startLine", out var extractStartElement)
                        && extractStartElement.TryGetInt32(out var extractStart)
                        && document.RootElement.TryGetProperty("endLine", out var extractEndElement)
                        && extractEndElement.TryGetInt32(out var extractEnd)
                        && extractStart >= 1
                        && extractEnd >= extractStart
                        && document.RootElement.TryGetProperty("newName", out var extractNameElement)
                        && extractNameElement.GetString() is { Length: > 0 } extractName
                    )
                    {
                        ExtractMethodRequested?.Invoke(extractRequestId, extractStart, extractEnd, extractName);
                    }

                    break;

                case "renameModule":
                    if (
                        document.RootElement.TryGetProperty("id", out var modRenameId)
                        && modRenameId.TryGetInt32(out var modRenameRequestId)
                        && document.RootElement.TryGetProperty("module", out var modRenameElement)
                        && modRenameElement.GetString() is { Length: > 0 } modRenameModule
                        && document.RootElement.TryGetProperty("newName", out var modNewNameElement)
                        && modNewNameElement.GetString() is { Length: > 0 } modNewName
                    )
                    {
                        var modProject = document.RootElement.TryGetProperty("project", out var modOwner)
                            ? modOwner.GetString()
                            : null;
                        ModuleRenameRequested?.Invoke(modRenameRequestId, modRenameModule, modProject, modNewName);
                    }

                    break;

                case "definition":
                case "references":
                    if (
                        document.RootElement.TryGetProperty("id", out var navId)
                        && navId.TryGetInt32(out var navRequestId)
                        && document.RootElement.TryGetProperty("offset", out var navOffsetElement)
                        && navOffsetElement.TryGetInt32(out var navOffset)
                        && navOffset >= 0
                    )
                    {
                        // The declaration counts as a use unless the page says otherwise, which
                        // is what the editor's own "find all references" means by the word.
                        var includeDeclaration = !document.RootElement.TryGetProperty(
                            "includeDeclaration",
                            out var declElement
                        )
                            || declElement.ValueKind != JsonValueKind.False;

                        // Named by the page when it knows which module it means: a lens in
                        // the other half of a split. Unnamed, the shown module is the one asked.
                        var navModule = document.RootElement.TryGetProperty("module", out var navModuleElement)
                            && navModuleElement.ValueKind == JsonValueKind.String
                            ? navModuleElement.GetString()
                            : null;
                        var navProject = document.RootElement.TryGetProperty("project", out var navProjectElement)
                            && navProjectElement.ValueKind == JsonValueKind.String
                            ? navProjectElement.GetString()
                            : null;

                        NavigationRequested?.Invoke(
                            navRequestId,
                            navOffset,
                            type.GetString() == "references",
                            includeDeclaration,
                            string.IsNullOrEmpty(navModule) ? null : navModule,
                            navProject
                        );
                    }

                    break;

                case "referenceCount":
                    if (
                        document.RootElement.TryGetProperty("id", out var countId)
                        && countId.TryGetInt32(out var countRequestId)
                        && document.RootElement.TryGetProperty("module", out var countModuleElement)
                        && countModuleElement.ValueKind == JsonValueKind.String
                        && countModuleElement.GetString() is { Length: > 0 } countModule
                        && document.RootElement.TryGetProperty("offset", out var countOffsetElement)
                        && countOffsetElement.TryGetInt32(out var countOffset)
                        && countOffset >= 0
                    )
                    {
                        var countProject = document.RootElement.TryGetProperty("project", out var countOwner)
                            && countOwner.ValueKind == JsonValueKind.String
                            ? countOwner.GetString()
                            : null;
                        ReferenceCountRequested?.Invoke(countRequestId, countModule, countProject, countOffset);
                    }

                    break;

                case "loopSync":
                    if (
                        document.RootElement.TryGetProperty("id", out var loopId)
                        && loopId.TryGetInt32(out var loopRequestId)
                        && document.RootElement.TryGetProperty("offset", out var loopOffsetElement)
                        && loopOffsetElement.TryGetInt32(out var loopOffset)
                        && loopOffset >= 0
                    )
                    {
                        LoopSyncRequested?.Invoke(loopRequestId, loopOffset);
                    }

                    break;

                case "changes":
                    if (
                        document.RootElement.TryGetProperty("id", out var changesId)
                        && changesId.TryGetInt32(out var changesRequestId)
                    )
                    {
                        // Everything but the id is the route's own arguments, so the pane and the
                        // xlide api ask the same question in the same words.
                        ChangesRequested?.Invoke(changesRequestId, UnpackRouteArguments(document.RootElement));
                    }

                    break;

                case "api":
                    if (
                        document.RootElement.TryGetProperty("id", out var apiId)
                        && apiId.TryGetInt32(out var apiRequestId)
                    )
                    {
                        ApiRequested?.Invoke(apiRequestId, UnpackRouteArguments(document.RootElement));
                    }

                    break;

                case "sync":
                    if (
                        document.RootElement.TryGetProperty("id", out var syncId)
                        && syncId.TryGetInt32(out var syncRequestId)
                    )
                    {
                        // Everything but the id is passed through as the service's own arguments,
                        // so the dialog and the xlide api hand it identical requests.
                        var syncArguments = UnpackRouteArguments(document.RootElement, excludeBody: true);
                        var syncBody = document.RootElement.TryGetProperty("body", out var syncBodyElement)
                            ? syncBodyElement.GetString() ?? string.Empty
                            : string.Empty;
                        SyncRequested?.Invoke(syncRequestId, syncArguments, syncBody);
                    }

                    break;

                case "scm":
                    if (
                        document.RootElement.TryGetProperty("id", out var scmId)
                        && scmId.TryGetInt32(out var scmRequestId)
                    )
                    {
                        // The sync message's unpacking: every string field but the id and the
                        // body is the route's own argument, so the pane and the xlide api ask
                        // the same question in the same words.
                        var scmArguments = UnpackRouteArguments(document.RootElement, excludeBody: true);
                        var scmBody = document.RootElement.TryGetProperty("body", out var scmBodyElement)
                            ? scmBodyElement.GetString() ?? string.Empty
                            : string.Empty;
                        ScmRequested?.Invoke(scmRequestId, scmArguments, scmBody);
                    }

                    break;

                case "powerQuery":
                    if (
                        document.RootElement.TryGetProperty("id", out var pqId)
                        && pqId.ValueKind == JsonValueKind.Number
                        && pqId.TryGetInt32(out var pqRequestId)
                    )
                    {
                        var pqArguments = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                        foreach (var pqField in document.RootElement.EnumerateObject())
                        {
                            if (pqField.Name is "type" or "id" or "body")
                            {
                                continue;
                            }

                            if (
                                pqField.Value.ValueKind == JsonValueKind.String
                                && pqField.Value.GetString() is { } argument
                                && (argument.Length > 0
                                    || string.Equals(pqField.Name, "description", StringComparison.OrdinalIgnoreCase))
                            )
                            {
                                pqArguments[pqField.Name] = argument;
                            }

                            else if (
                                pqField.Value.ValueKind is JsonValueKind.Number
                                    or JsonValueKind.True
                                    or JsonValueKind.False
                            )
                            {
                                pqArguments[pqField.Name] = pqField.Value.GetRawText();
                            }
                        }

                        var pqBody = document.RootElement.TryGetProperty("body", out var pqBodyElement)
                            && pqBodyElement.ValueKind == JsonValueKind.String
                            ? pqBodyElement.GetString() ?? string.Empty
                            : string.Empty;
                        PowerQueryRequested?.Invoke(pqRequestId, pqArguments, pqBody);
                    }

                    break;

                case "pqModalState":
                    if (
                        document.RootElement.TryGetProperty("open", out var pqModalOpenEl)
                        && pqModalOpenEl.ValueKind is JsonValueKind.True or JsonValueKind.False
                    )
                    {
                        PowerQueryModalStateChanged?.Invoke(pqModalOpenEl.GetBoolean());
                    }

                    break;

                case "pqDirtyState":
                    if (
                        document.RootElement.TryGetProperty("dirty", out var pqDirtyEl)
                        && pqDirtyEl.ValueKind is JsonValueKind.True or JsonValueKind.False
                    )
                    {
                        PowerQueryDirtyStateChanged?.Invoke(pqDirtyEl.GetBoolean());
                    }

                    break;

                case "outline":
                    if (
                        document.RootElement.TryGetProperty("id", out var outlineId)
                        && outlineId.TryGetInt32(out var outlineRequestId)
                        && document.RootElement.TryGetProperty("module", out var outlineModuleElement)
                        && outlineModuleElement.GetString() is { Length: > 0 } outlineModule
                    )
                    {
                        var outlineProject = document.RootElement.TryGetProperty("project", out var outlineOwner)
                            ? outlineOwner.GetString()
                            : null;
                        OutlineRequested?.Invoke(outlineRequestId, outlineModule, outlineProject);
                    }

                    break;

                case "codeObjects":
                    if (
                        document.RootElement.TryGetProperty("id", out var objectsId)
                        && objectsId.TryGetInt32(out var objectsRequestId)
                        && document.RootElement.TryGetProperty("module", out var objectsModuleElement)
                        && objectsModuleElement.GetString() is { Length: > 0 } objectsModule
                    )
                    {
                        CodeObjectsRequested?.Invoke(
                            objectsRequestId,
                            objectsModule,
                            document.RootElement.TryGetProperty("project", out var objectsOwner)
                                ? objectsOwner.GetString()
                                : null,
                            document.RootElement.TryGetProperty("text", out var objectsText)
                                ? objectsText.GetString()
                                : null
                        );
                    }

                    break;

                case "eventHandler":
                    if (
                        document.RootElement.TryGetProperty("module", out var handlerModuleElement)
                        && handlerModuleElement.GetString() is { Length: > 0 } handlerModule
                        && document.RootElement.TryGetProperty("object", out var handlerObjectElement)
                        && handlerObjectElement.GetString() is { Length: > 0 } handlerObject
                        && document.RootElement.TryGetProperty("event", out var handlerEventElement)
                        && handlerEventElement.GetString() is { Length: > 0 } handlerEvent
                    )
                    {
                        EventHandlerRequested?.Invoke(
                            handlerModule,
                            document.RootElement.TryGetProperty("project", out var handlerOwner)
                                ? handlerOwner.GetString()
                                : null,
                            handlerObject,
                            handlerEvent
                        );
                    }

                    break;

                case "designerAutoSize":
                    if (
                        document.RootElement.TryGetProperty("id", out var fitId)
                        && fitId.TryGetInt32(out var fitRequestId)
                        && document.RootElement.TryGetProperty("module", out var fitModuleElement)
                        && fitModuleElement.GetString() is { Length: > 0 } fitModule
                        && document.RootElement.TryGetProperty("control", out var fitControlElement)
                        && fitControlElement.GetString() is { Length: > 0 } fitControl
                    )
                    {
                        var fitProject = document.RootElement.TryGetProperty("project", out var fitOwner)
                            ? fitOwner.GetString()
                            : null;
                        DesignerAutoSizeRequested?.Invoke(fitRequestId, fitModule, fitProject, fitControl);
                    }

                    break;

                case "semanticTokens":
                    if (
                        document.RootElement.TryGetProperty("id", out var colourId)
                        && colourId.TryGetInt32(out var colourRequestId)
                        && document.RootElement.TryGetProperty("module", out var colourModuleElement)
                        && colourModuleElement.GetString() is { Length: > 0 } colourModule
                    )
                    {
                        var colourProject = document.RootElement.TryGetProperty("project", out var colourOwner)
                            ? colourOwner.GetString()
                            : null;
                        SemanticTokensRequested?.Invoke(colourRequestId, colourModule, colourProject);
                    }

                    break;

                case "search":
                case "replaceAll":
                    if (
                        document.RootElement.TryGetProperty("id", out var searchId)
                        && searchId.TryGetInt32(out var searchRequestId)
                        && document.RootElement.TryGetProperty("query", out var queryElement)
                        && queryElement.GetString() is { Length: > 0 } query
                    )
                    {
                        var matchCase = document.RootElement.TryGetProperty("matchCase", out var caseElement)
                            && caseElement.ValueKind is JsonValueKind.True;
                        var wholeWord = document.RootElement.TryGetProperty("wholeWord", out var wordElement)
                            && wordElement.ValueKind is JsonValueKind.True;
                        var asPattern = document.RootElement.TryGetProperty("regex", out var patternElement)
                            && patternElement.ValueKind is JsonValueKind.True;
                        var codeOnly = document.RootElement.TryGetProperty("codeOnly", out var codeOnlyElement)
                            && codeOnlyElement.ValueKind is JsonValueKind.True;
                        var preserveCase = document.RootElement.TryGetProperty(
                            "preserveCase",
                            out var preserveCaseElement
                        )
                            && preserveCaseElement.ValueKind is JsonValueKind.True;
                        var scope = document.RootElement.TryGetProperty("scope", out var scopeElement)
                            ? scopeElement.GetString() ?? "module"
                            : "module";

                        if (type.GetString() == "search")
                        {
                            SearchRequested?.Invoke(
                                searchRequestId,
                                query,
                                matchCase,
                                wholeWord,
                                asPattern,
                                codeOnly,
                                scope
                            );
                        }

                        else
                        {
                            var replacement = document.RootElement.TryGetProperty(
                                "replacement",
                                out var replacementElement
                            )
                                ? replacementElement.GetString() ?? string.Empty
                                : string.Empty;
                            ReplaceAllRequested?.Invoke(
                                searchRequestId,
                                query,
                                matchCase,
                                wholeWord,
                                asPattern,
                                codeOnly,
                                preserveCase,
                                scope,
                                replacement
                            );
                        }
                    }

                    break;

                case "trace":
                    // The page's own words, in the only log support can read.
                    if (
                        document.RootElement.TryGetProperty("text", out var trace)
                        && trace.GetString() is { Length: > 0 } traced
                    )
                    {
                        Log.Info($"page: {traced}");
                    }

                    break;

                case "editProperty":
                    if (
                        document.RootElement.TryGetProperty("component", out var owner)
                        && owner.GetString() is { Length: > 0 } ownerName
                        && document.RootElement.TryGetProperty("name", out var propertyName)
                        && propertyName.GetString() is { Length: > 0 } property
                        && document.RootElement.TryGetProperty("value", out var newValue)
                        && newValue.GetString() is { } value
                    )
                    {
                        PropertyEditRequested?.Invoke(ownerName, property, value);
                    }

                    break;

                case "pickPicture":
                    if (
                        document.RootElement.TryGetProperty("component", out var pictureOwner)
                        && pictureOwner.GetString() is { Length: > 0 } pictureOwnerName
                        && document.RootElement.TryGetProperty("name", out var pictureProperty)
                        && pictureProperty.GetString() is { Length: > 0 } pictureName
                    )
                    {
                        PicturePickRequested?.Invoke(pictureOwnerName, pictureName);
                    }

                    break;
            }
        }

        catch (Exception ex) when (ex is JsonException or InvalidOperationException)
        {
            Log.Warn("editor surface: a message from the page was not valid");
        }
    }

    /// <summary>One page edit: the shadow rebuilt from its ranges, the engine told, the write and
    /// the analysis armed. Timed by its caller for the perf route.</summary>
    private void HandleContentChanged(JsonDocument document)
    {
        // The message names the document it edits (decision 12); the active one
        // stands in only for a page too old to say, which no shipped pairing is.
        var editedDoc = document.RootElement.TryGetProperty("moduleName", out var editedName)
            && editedName.GetString() is { Length: > 0 } editedModule
            ? (_docs.TryGetValue(
                DocKey(
                    editedModule,
                    document.RootElement.TryGetProperty("project", out var editedProject)
                        ? editedProject.GetString()
                        : null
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
                document.RootElement.TryGetProperty("seq", out var seqElement)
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

            if (
                document.RootElement.TryGetProperty("changes", out var changeSet)
                && changeSet.ValueKind == JsonValueKind.Array
            )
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
                    document.RootElement.TryGetProperty("fullLength", out var lengthElement)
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
                var typedByHand = !document.RootElement.TryGetProperty("source", out var madeBy)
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

    /// <summary>
    /// The position chain in a menu message, or null when it is malformed. Positions are one-based
    /// because the editor's collections are.
    /// </summary>
    private static int[]? PathOf(JsonElement message)
    {
        if (!message.TryGetProperty("path", out var path) || path.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        var result = new int[path.GetArrayLength()];
        var i = 0;

        foreach (var element in path.EnumerateArray())
        {
            if (!element.TryGetInt32(out result[i]) || result[i] < 1)
            {
                return null;
            }

            i++;
        }

        return result;
    }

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
    /// Renders what the page reported about its own start-up, so the cost of putting a surface over
    /// a pane is a measured number in the log rather than an impression.
    /// </summary>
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

    private static Dictionary<string, string> UnpackRouteArguments(JsonElement root, bool excludeBody = false)
    {
        var arguments = new Dictionary<string, string>(StringComparer.Ordinal);

        foreach (var field in root.EnumerateObject())
        {
            if (field.Name is "type" or "id" || (excludeBody && field.Name == "body"))
            {
                continue;
            }

            if (field.Value.ValueKind == JsonValueKind.String && field.Value.GetString() is { Length: > 0 } argument)
            {
                arguments[field.Name] = argument;
            }
        }

        return arguments;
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
