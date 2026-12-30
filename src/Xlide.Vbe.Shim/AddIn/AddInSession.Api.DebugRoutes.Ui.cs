using System.Runtime.InteropServices;
using System.Text.Json;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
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
    private string? TryAnswerDebugUiRoute(ApiServer.ApiRequest request)
    {
        switch (request.Route)
        {
            case "designer" when request.Query.TryGetValue("module", out var designerModule)
                && designerModule.Length > 0:
                {
                    // A UserForm's design, read and mutated through the MSForms designer object
                    // model - docs/userform-designer.md's M1 instrument. No action reads; add,
                    // remove and set are the three mutations a form fixture is made of, and they
                    // go through the same model the native toolbox calls, which is what keeps a
                    // form built here byte-compatible with one built by hand.
                    request.Query.TryGetValue("project", out var designerProject);

                    if (!request.Query.TryGetValue("action", out var designerAction) || designerAction.Length == 0)
                    {
                        // format=markup answers the same walk projected through Core's printer:
                        // the form as text, in the markup layer's dialect.
                        return request.Query.TryGetValue("format", out var designerFormat)
                            && string.Equals(designerFormat, "markup", StringComparison.OrdinalIgnoreCase)
                            ? DesignerMarkup(designerModule, designerProject)
                            : DesignerRead(designerModule, designerProject);
                    }

                    switch (designerAction)
                    {
                        case "applyMarkup":
                            return request.Body.Length > 0
                                ? DesignerApplyMarkup(designerModule, designerProject, request.Body)
                                : HostError("applyMarkup takes the markup document as the request body");

                        case "add":
                            {
                                request.Query.TryGetValue("type", out var addType);

                                if (addType is not { Length: > 0 })
                                {
                                    return HostError("add needs type=<control kind or ProgID>");
                                }

                                request.Query.TryGetValue("name", out var addName);
                                request.Query.TryGetValue("parent", out var addParent);
                                request.Query.TryGetValue("left", out var addLeft);
                                request.Query.TryGetValue("top", out var addTop);
                                request.Query.TryGetValue("width", out var addWidth);
                                request.Query.TryGetValue("height", out var addHeight);
                                return DesignerAdd(
                                    designerModule,
                                    designerProject,
                                    addType,
                                    addName,
                                    addParent,
                                    DesignerNumber(addLeft),
                                    DesignerNumber(addTop),
                                    DesignerNumber(addWidth),
                                    DesignerNumber(addHeight)
                                );
                            }

                        case "remove":
                            return request.Query.TryGetValue("name", out var removeName) && removeName.Length > 0
                                ? DesignerRemove(designerModule, designerProject, removeName)
                                : HostError("remove needs name=<control>");

                        case "set":
                            {
                                request.Query.TryGetValue("name", out var setName);
                                request.Query.TryGetValue("property", out var setProperty);
                                request.Query.TryGetValue("value", out var setValue);
                                request.Query.TryGetValue("as", out var setAs);
                                return setProperty is { Length: > 0 } && setValue is not null
                                    ? DesignerSet(
                                        designerModule,
                                        designerProject,
                                        setName,
                                        setProperty,
                                        setValue,
                                        setAs
                                    )
                                    : HostError(
                                        "set needs property= and value=; name= targets a control, omitted targets the form"
                                    );
                            }

                        case "zorder":
                            {
                                request.Query.TryGetValue("name", out var zName);
                                request.Query.TryGetValue("to", out var zTo);
                                return zName is { Length: > 0 }
                                    ? DesignerZOrder(
                                        designerModule,
                                        designerProject,
                                        zName,
                                        !string.Equals(zTo, "back", StringComparison.OrdinalIgnoreCase)
                                    )
                                    : HostError("zorder needs name=<control> and to=front|back");
                            }

                        case "autosize":
                            {
                                request.Query.TryGetValue("name", out var fitName);
                                return designerModule is { Length: > 0 } && fitName is { Length: > 0 }
                                    ? DesignerAutoSize(designerModule, designerProject, fitName)
                                    : HostError("autosize needs module=<form> and name=<control>");
                            }

                        case "liveness":
                            return DesignerLiveness();

                        case "baseline":
                            return designerModule is { Length: > 0 }
                                ? DesignerBaseline(designerModule, designerProject)
                                : HostError("baseline needs module=<form>");

                        default:
                            return HostError(
                                $"designer action '{designerAction}' is not add, remove, set, zorder, "
                                    + "liveness or baseline"
                            );
                    }
                }

            case "component" when request.Query.TryGetValue("action", out var componentAction):
                {
                    // Adding, renaming and removing components, from INSIDE.
                    //
                    // This is what a fixture is made of, and until now it was the one thing a harness
                    // had to reach in through `Workbook.VBProject` for - which needs "Trust access to
                    // the VBA project object model" turned on. The add-in is already past that gate:
                    // the host hands it the VBE at OnConnection. So the fixture can be built through
                    // the door, and the setting can stay off (2026-08-07).
                    request.Query.TryGetValue("name", out var componentName);
                    request.Query.TryGetValue("project", out var componentProject);
                    var componentOwner = ResolveNamedProject(componentProject, out var componentUnknown)
                        ?? _shownProject;

                    if (componentUnknown is not null)
                    {
                        return HostError(componentUnknown);
                    }

                    // A STOPPED PROJECT WILL NOT TAKE COMPONENTS EITHER, and says so only as a bare
                    // COM error naming nothing - the same shape as the write path's, and refused for
                    // the same reason (issue #6). Adding or removing a module in break mode means
                    // resetting the developer's run, which is theirs to decide.
                    // Read-only exports (`export` and `stageDrag`) do not mutate VBComponents and
                    // are safe while paused in Break Mode; mutations (`add`, `remove`, `rename`)
                    // would reset the project and lose the developer's run.
                    if (componentAction is not ("export" or "stageDrag") && ProjectModeNow() != DesignMode)
                    {
                        return HostError(
                            $"the project is stopped in the debugger, so '{componentName}' "
                                + "was not touched. Changing components now would reset it and lose the run. "
                                + "Press Reset in the editor, or POST command?name=reset, and ask again."
                        );
                    }

                    try
                    {
                        switch (componentAction)
                        {
                            case "add":
                                {
                                    request.Query.TryGetValue("kind", out var kindText);
                                    return AddComponent(kindText, componentName, componentProject, componentOwner);
                                }

                            case "remove":
                                {
                                    if (componentName is not { Length: > 0 })
                                    {
                                        return HostError("remove needs a name");
                                    }

                                    // THE PRODUCT'S OWN REMOVAL, not a second one written here.
                                    //
                                    // This used to be its own COM call: find the component, call Remove,
                                    // republish. That was true of the collection and false of everything
                                    // else - the page's unwritten edits were left to be flushed into a
                                    // module that no longer existed, and this session went on holding a
                                    // baseline and breakpoints for it. A harness removing a component saw
                                    // a different machine state than a developer removing the same one
                                    // from the tree, which is exactly what the api is not allowed to do.
                                    var refused = RemoveComponent(componentName, componentProject);

                                    if (refused is not null)
                                    {
                                        return HostError(refused);
                                    }

                                    return System.Text.Json.JsonSerializer.Serialize(
                                        new DebugComponentReply(true, componentName, "remove"),
                                        DebugJsonContext.Default.DebugComponentReply
                                    );
                                }

                            case "rename":
                                {
                                    // The COMPONENT only. Renaming a module AND everything that names it
                                    // is `renameModule` through the page, which is a different operation
                                    // with an engine behind it; this is the fixture-building primitive.
                                    if (
                                        componentName is not { Length: > 0 }
                                        || !request.Query.TryGetValue("newName", out var newName)
                                        || newName.Length == 0
                                    )
                                    {
                                        return HostError("rename needs name and newName");
                                    }

                                    using var target = FindComponent(componentName, componentOwner, out _);

                                    if (target is null)
                                    {
                                        return HostError($"'{componentName}' is not a component of this project");
                                    }

                                    _editorSurface?.FlushEdits();
                                    target.SetString("Name", newName);
                                    var readBack = target.GetString("Name") ?? newName;
                                    Log.Info($"component: renamed {componentName} to {readBack}");

                                    // THE SESSION'S OWN ADOPTION, for the reason `remove` above gives.
                                    // Setting the name on the component renames it in the collection and
                                    // nowhere else: the write baseline and the breakpoint record are both
                                    // keyed by module name, so they stayed under the old one and stopped
                                    // describing anything. A breakpoint the developer can see and the
                                    // session can no longer find is the same defect the removal path was
                                    // fixed for. AdoptRename re-keys both, moves the properties target,
                                    // reloads the surface when the shown module is the one that moved,
                                    // and calls ComponentsChanged itself.
                                    AdoptRename(componentName, readBack, componentOwner);

                                    return System.Text.Json.JsonSerializer.Serialize(
                                        new DebugComponentReply(true, readBack, "rename"),
                                        DebugJsonContext.Default.DebugComponentReply
                                    );
                                }

                            case "export":
                                {
                                    if (
                                        componentName is not { Length: > 0 }
                                        || !request.Query.TryGetValue("path", out var exportPath)
                                        || exportPath.Length == 0
                                    )
                                    {
                                        return HostError("export needs name and path");
                                    }

                                    var exportRefused = ExportComponentToPath(
                                        componentName,
                                        componentOwner,
                                        exportPath,
                                        out var exportedName
                                    );

                                    if (exportRefused is not null)
                                    {
                                        return HostError(exportRefused);
                                    }

                                    return System.Text.Json.JsonSerializer.Serialize(
                                        new DebugComponentReply(true, exportedName, "export", [exportPath]),
                                        DebugJsonContext.Default.DebugComponentReply
                                    );
                                }

                            case "stageDrag":
                                {
                                    if (componentName is not { Length: > 0 })
                                    {
                                        return HostError("stageDrag needs name");
                                    }

                                    request.Query.TryGetValue("format", out var dragFormat);
                                    var dragAsText = string.Equals(
                                        dragFormat,
                                        "txt",
                                        StringComparison.OrdinalIgnoreCase
                                    );
                                    var stageRefused = StageComponentForDrag(
                                        componentName,
                                        componentOwner,
                                        dragAsText,
                                        out var stageDir,
                                        out var stagedPaths,
                                        out var stagedName
                                    );

                                    if (stageRefused is not null)
                                    {
                                        TryDeleteDirectory(stageDir);
                                        return HostError(stageRefused);
                                    }

                                    try
                                    {
                                        var dataObj = Interop.ShellFileDrag.CreateFileDataObject(stagedPaths);

                                        if (dataObj == 0)
                                        {
                                            return HostError("ShellFileDrag.CreateFileDataObject returned 0");
                                        }

                                        try
                                        {
                                            if (!Interop.ShellFileDrag.HasCfHdrop(dataObj))
                                            {
                                                return HostError("staged IDataObject does not expose CF_HDROP");
                                            }
                                        }

                                        finally
                                        {
                                            Interop.ShellFileDrag.ReleaseComPointer(dataObj);
                                        }

                                        var fileNames = stagedPaths
                                            .Select(Path.GetFileName)
                                            .Where(f => f is not null)
                                            .Cast<string>()
                                            .ToArray();
                                        return System.Text.Json.JsonSerializer.Serialize(
                                            new DebugComponentReply(true, stagedName, "stageDrag", fileNames),
                                            DebugJsonContext.Default.DebugComponentReply
                                        );
                                    }

                                    finally
                                    {
                                        TryDeleteDirectory(stageDir);
                                    }
                                }

                            default:
                                return HostError(
                                    $"unknown action {componentAction}; use add, remove, rename, export or stageDrag"
                                );
                        }
                    }

                    catch (Exception ex)
                    {
                        Log.Error($"component: {componentAction} failed", ex);
                        return HostError($"{componentAction} failed: {ex.Message.Trim()}");
                    }
                }

            case "pane" when request.Query.TryGetValue("action", out var paneAction)
                && request.Query.TryGetValue("module", out var paneModule)
                && paneModule.Length > 0:
                {
                    // Opening and CLOSING a module's pane.
                    //
                    // `caret` opens one on the way to a line, and until now nothing closed one - so
                    // every test of what the tab strip does when a tab goes had to reach into the
                    // page's private workspace through eval, which is a test of the probe as much as
                    // of the thing. Four defects in the strip this week were found that way and each
                    // one needed the reach rewritten (2026-08-07).
                    request.Query.TryGetValue("project", out var paneProject);
                    var paneOwner = ResolveNamedProject(paneProject, out var paneUnknown) ?? _shownProject;

                    if (paneUnknown is not null)
                    {
                        return HostError(paneUnknown);
                    }

                    switch (paneAction)
                    {
                        case "open":
                            // The workbook is PASSED ON. It was computed and then dropped, so
                            // `project=` did nothing at all on open and a bare name resolved
                            // shown-project-first - meaning the second workbook's copy of a shared
                            // module name could not be opened from a script by any argument.
                            //
                            // That is why the two-workbook state was unreachable from the harness, and
                            // why every defect in this class had to be found by hand. A stress walk
                            // seeded with both workbooks' Helpers silently held only one of them and
                            // passed its label checks vacuously (2026-08-07).
                            // And its answer is the show's answer: opening a module that is not there
                            // replied ok, which is the same lie the write route told about a module
                            // that is not there (2026-08-09).
                            //
                            // `face=design` opens a form's DESIGNER TAB instead - the same method
                            // the page's own activate uses, so the api leaves the state the click
                            // would (the mirror rule). Its refusals go to the surface as notices,
                            // the way the click's do; the route reads the tab's presence back from
                            // the published strip rather than being answered twice.
                            if (request.Query.TryGetValue("face", out var paneFace) && paneFace == "design")
                            {
                                OpenDesignerTab(paneModule, DisplayFromProjectId(paneOwner));
                                var openedTab = _designerTabs.Any(
                                    tab => string.Equals(tab.Module, paneModule, StringComparison.OrdinalIgnoreCase)
                                        && (paneOwner is null
                                            || string.Equals(
                                                tab.ProjectId,
                                                paneOwner,
                                                StringComparison.OrdinalIgnoreCase
                                            ))
                                );
                                return openedTab ? HostOk() : HostError($"{paneModule} has no designer tab to open");
                            }

                            var showed = ShowModule(paneModule, DisplayFromProjectId(paneOwner));
                            return showed is null ? HostOk() : HostError(showed);

                        case "close":
                            {
                                // Through the same gate the tab's own X uses, so a module with unwritten
                                // edits gets the question rather than the guillotine - and `action` is how
                                // a caller answers it in advance.
                                //
                                // And its answer is the close's answer, for the reason the `open` branch
                                // above gives: a save that would not save, a revert the module refused,
                                // and a confirm now standing on screen all left the tab where it was and
                                // all replied ok.
                                if (request.Query.TryGetValue("face", out var closeFace) && closeFace == "design")
                                {
                                    // A designer tab has no unsaved-text question on this side; the
                                    // page owns unapplied markup and asks its own.
                                    CloseDesignerTab(paneModule, DisplayFromProjectId(paneOwner));
                                    return HostOk();
                                }

                                request.Query.TryGetValue("answer", out var closeAnswer);
                                var closed = OnModuleCloseRequested(
                                    paneModule,
                                    DisplayFromProjectId(paneOwner),
                                    closeAnswer
                                );
                                return System.Text.Json.JsonSerializer.Serialize(
                                    new DebugCloseReply(closed.Closed, closed.Detail, closed.Awaiting),
                                    DebugJsonContext.Default.DebugCloseReply
                                );
                            }

                        case "closeNative":
                            {
                                // The OTHER direction: the host's own pane window closing, which is what
                                // a developer's click on the native child's close box produces - and the
                                // direction the 2026-08-04 dead-tab defect lived in, because a HIDDEN
                                // pane's close fires no Changed and the strip kept its tab. Until this
                                // existed that path could only be produced through Application.VBE from
                                // outside, which project trust gates; in here the pane list is ours.
                                //
                                // A DESIGNATED DEVIATION from `close` above, and the deviation is the
                                // subject: the native close box asks no unwritten-edits question - that
                                // question belongs to the page's tab X - so none is asked here. The tab
                                // disappears because the tracker notices the window go, not because this
                                // route told the page anything.
                                var went = CloseThroughObjectModel(paneModule, paneOwner);
                                return System.Text.Json.JsonSerializer.Serialize(
                                    new DebugCloseReply(
                                        went,
                                        went
                                            ? "the pane's window was closed through the editor's own pane list"
                                            : $"no pane of {paneModule} exists to close",
                                        null
                                    ),
                                    DebugJsonContext.Default.DebugCloseReply
                                );
                            }

                        default:
                            return HostError($"unknown action {paneAction}; use open, close or closeNative");
                    }
                }

            case "palette" when request.Query.TryGetValue("action", out var paletteAction):
                {
                    // The palette's lifecycle, drivable. Summoning it always had a door (the
                    // objectBrowser command, which means SUMMON and not toggle); putting it away had
                    // none, so every probe that opened it either left it standing in front of the
                    // next probe or reached for a window message from outside (2026-08-12). Hiding
                    // is what the palette's own close box does - its WM_CLOSE handler hides, state
                    // intact, and the next summons presents the same page.
                    if (paletteAction != "hide")
                    {
                        return HostError($"unknown action {paletteAction}; use hide (objectBrowser is the summons)");
                    }

                    if (_browserPalette is not { } paletteToHide)
                    {
                        return System.Text.Json.JsonSerializer.Serialize(
                            new DebugVisibilityReply(false, "no palette exists; nothing to hide", false),
                            DebugJsonContext.Default.DebugVisibilityReply
                        );
                    }

                    paletteToHide.Hide();
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugVisibilityReply(
                            true,
                            "hidden, state intact; the objectBrowser command presents it again",
                            Win32.IsWindowVisible(paletteToHide.Handle)
                        ),
                        DebugJsonContext.Default.DebugVisibilityReply
                    );
                }

            case "frame" when request.Query.TryGetValue("action", out var frameAction):
                {
                    // The editor window itself, drivable: the one pair of gestures every developer
                    // makes daily and no route could produce - closing the editor and bringing it
                    // back. Closing shipped a crash once (lesson 27), and until now only a probe
                    // sending window messages from OUTSIDE the process could exercise it.
                    if (_frame == 0)
                    {
                        return HostError("the session has no editor frame to act on");
                    }

                    switch (frameAction)
                    {
                        case "close":
                            // POSTED, not sent, and that is the design: SC_CLOSE delivered by the
                            // pump after this body returns is byte-for-byte the developer's X click,
                            // and the editor runs its whole close path - the hide, the palette
                            // follow, the placement retreat - outside this request. So `visible`
                            // still reads true in this reply; the outcome is observed on
                            // state.frameVisible, the rule every posted effect on this door lives by.
                            Win32.PostMessage(_frame, Win32.WmSysCommand, Win32.ScClose, 0);
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(
                                    true,
                                    "SC_CLOSE posted; observe state.frameVisible for the outcome",
                                    Win32.IsWindowVisible(_frame)
                                ),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "show":
                            {
                                // The same end state Excel's own Developer > Visual Basic button reaches:
                                // the editor's main window made visible. Synchronous, so the answer here
                                // IS the outcome.
                                using var mainWindow = _editor.GetObject("MainWindow");
                                mainWindow?.SetBool("Visible", true);
                                var showing = Win32.IsWindowVisible(_frame);
                                return System.Text.Json.JsonSerializer.Serialize(
                                    new DebugVisibilityReply(
                                        showing,
                                        showing
                                            ? "the editor window is on screen"
                                            : "MainWindow was told to show and the frame still reads hidden",
                                        showing
                                    ),
                                    DebugJsonContext.Default.DebugVisibilityReply
                                );
                            }

                        case "native":
                            EnterNativeVbeMode();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(true, "switched to native VBE", _nativeVbeMode),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "xlide":
                            ExitNativeVbeMode();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(true, "returned to XLIDE", !_nativeVbeMode),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "toggleNative":
                            ToggleNativeVbeMode();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(
                                    true,
                                    _nativeVbeMode ? "switched to native VBE" : "returned to XLIDE",
                                    _nativeVbeMode
                                ),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        case "toggleImmediate":
                            ToggleNativeImmediate();
                            return System.Text.Json.JsonSerializer.Serialize(
                                new DebugVisibilityReply(
                                    true,
                                    _nativeImmediateOpen
                                        ? "opened native Immediate window"
                                        : "hid native Immediate window",
                                    _nativeImmediateOpen
                                ),
                                DebugJsonContext.Default.DebugVisibilityReply
                            );

                        default:
                            return HostError(
                                $"unknown action {frameAction}; use close, show, native, xlide, toggleNative, or toggleImmediate"
                            );
                    }
                }

            case "update":
                {
                    // THE SELF-UPDATER, one brain with the Check for updates dialog: the same state the
                    // dialog draws, and the same actions its buttons press. Bare, the state; with an
                    // action, the action is begun and the state answered AT ONCE - a check or a
                    // download runs off the host thread and a caller polls the bare GET for the
                    // outcome, which is what the dialog does too.
#if DEBUG
                    // The harness points the updater at a loopback feed serving a release of its own,
                    // so the whole path - feed, digest, download, launch - is driven without GitHub or
                    // a real installer. A debug door only: a shipped build reads GitHub and nothing
                    // else, and UpdateSource.Loopback refuses any address that is not 127.0.0.1.
                    if (request.Query.TryGetValue("feed", out var feed))
                    {
                        if (feed.Length == 0)
                        {
                            _updateSource = Xlide.Vbe.Core.Updates.UpdateSource.GitHub;
                        }

                        else
                        {
                            try
                            {
                                _updateSource = Xlide.Vbe.Core.Updates.UpdateSource.Loopback(new Uri(feed));
                            }

                            catch (Exception ex) when (ex is ArgumentException or UriFormatException)
                            {
                                return HostError($"feed must be http://127.0.0.1:<port>/...: {ex.Message.Trim()}");
                            }
                        }
                    }
#endif
                    if (
                        request.Query.TryGetValue("action", out var updateAction)
                        && updateAction.Length > 0
                        && OnUpdateAction(updateAction) is { } updateRefusal
                    )
                    {
                        return HostError(updateRefusal);
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        UpdateState(),
                        DebugJsonContext.Default.UpdateStateReply
                    );
                }

            case "undoRename":
                {
                    // The same path the editor's own Undo Rename takes. Here so a probe can prove a
                    // rename is reversible without driving the page, which is the half a rename test
                    // could never assert before.
                    //
                    // A DESIGNATED DEVIATION: this reaches the session's undo directly and does NOT go
                    // through the page's "Undo Rename" context-menu action, so it proves the operation
                    // is reversible and not that the menu item works. Drive the menu item itself with
                    // act("editorAction", {id: "xlide.undoRename"}) when that is the question.
                    //
                    // What it restored comes back now. It used to answer ran:true whether it had put
                    // six modules back, stopped halfway with the project in neither state, or found
                    // nothing to undo - and the sentence saying which went to the page under a request
                    // id this route invented, where no caller could read it.
                    var undone = UndoRename(0);
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugUndoRenameReply(undone.Undone, undone.From, undone.To, undone.Modules, undone.Stopped),
                        DebugJsonContext.Default.DebugUndoRenameReply
                    );
                }

            case "breakpoints":
                {
                    // Reading what is set. There has been a way to SET a breakpoint since the door
                    // landed and no way to ask what is set, which makes every debugger assertion a
                    // matter of remembering what the test did rather than looking (2026-08-07).
                    // Reported from the record's own spellings, not from the key. The key is
                    // lowercased so that two workbooks holding Helpers and helpers are holding the
                    // same module, and a first version handed that key back: the route answered
                    // `helpers @ renamefixture.xlsm`, so a caller comparing against the name on
                    // screen matched nothing. A door that mangles its own answers is worse than one
                    // that refuses (2026-08-08).
                    var rows = _breakpoints.Values
                        .Where(record => record.Lines.Count > 0)
                        .OrderBy(record => record.Project, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(record => record.Module, StringComparer.OrdinalIgnoreCase)
                        .Select(record => new DebugBreakpointRow(record.Module, record.Project, [.. record.Lines]))
                        .ToArray();

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugBreakpointsReply(rows, _lastPublishedMode),
                        DebugJsonContext.Default.DebugBreakpointsReply
                    );
                }
        }

        return null;
    }
}
