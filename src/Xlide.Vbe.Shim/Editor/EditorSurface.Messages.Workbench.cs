using System.Text.Json;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Hosting;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Inbound workbench, settings, component, form-designer, test, and service-route messages for
/// <see cref="EditorSurface"/>.
/// </summary>
internal sealed partial class EditorSurface : IDisposable
{
    private bool TryHandleWorkbenchMessage(string messageType, JsonElement root)
    {
        switch (messageType)
        {
            case "resetAllSettings":
                ResetAllSettingsRequested?.Invoke();
                return true;

            case "hotkeyRecording":
                if (
                    root.TryGetProperty("active", out var recordingValue)
                    && recordingValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                )
                {
                    HotkeyRecordingChanged?.Invoke(recordingValue.GetBoolean());
                }

                return true;

            case "uiStateChanged":
                if (
                    root.TryGetProperty("key", out var stateKey)
                    && stateKey.ValueKind == JsonValueKind.String
                    && stateKey.GetString() is "paneLayout"
                        or "sourceControl"
                        or "editorGroups"
                        or "snippets"
                        or "referencesDialog"
                        && root.TryGetProperty("value", out var stateValue)
                        && stateValue.ValueKind == JsonValueKind.String
                        && stateValue.GetString() is { Length: <= 65536 } jsonState
                )
                {
                    using var checkedState = JsonDocument.Parse(jsonState);

                    if (checkedState.RootElement.ValueKind == JsonValueKind.Object)
                        UiStateChangeRequested?.Invoke(stateKey.GetString()!, jsonState);
                }

                return true;

            case "themeShown":
                if (
                    root.TryGetProperty("light", out var lightValue)
                    && lightValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                )
                {
                    // The name too, since #265: "light", "dark" or a color theme's id.
                    var named = root.TryGetProperty("theme", out var nameValue)
                        && nameValue.ValueKind == JsonValueKind.String
                        ? nameValue.GetString()
                        : null;
                    var ground = root.TryGetProperty("ground", out var groundValue)
                        && groundValue.ValueKind == JsonValueKind.String
                        ? groundValue.GetString()
                        : null;
                    ThemeShown?.Invoke(lightValue.GetBoolean(), named, ground);
                }

                return true;

            case "panel":
                if (root.TryGetProperty("name", out var panel) && panel.GetString() is { Length: > 0 } panelName)
                {
                    var open = !root.TryGetProperty("open", out var isOpen) || isOpen.ValueKind != JsonValueKind.False;

                    PanelChanged?.Invoke(panelName, open);
                }

                return true;

            case "evaluate":
                if (
                    root.TryGetProperty("text", out var expression) && expression.GetString() is { Length: > 0 } entered
                )
                {
                    EvaluateRequested?.Invoke(entered);
                }

                return true;

            case "openExternal":
                if (root.TryGetProperty("url", out var address) && address.GetString() is { Length: > 0 } addressAsked)
                {
                    ExternalOpenRequested?.Invoke(addressAsked);
                }

                return true;

            case "update":
                if (
                    root.TryGetProperty("action", out var updateAction)
                    && updateAction.GetString() is { Length: > 0 } updateAsked
                )
                {
                    UpdateActionRequested?.Invoke(updateAsked);
                }

                return true;

            case "requestDocument":
                if (
                    root.TryGetProperty("module", out var documentName)
                    && documentName.GetString() is { Length: > 0 } documentAsked
                )
                {
                    DocumentRequested?.Invoke(
                        documentAsked,
                        root.TryGetProperty("project", out var documentOwner) ? documentOwner.GetString() : null
                    );
                }

                return true;

            case "requestFormMarkup":
                if (
                    root.TryGetProperty("module", out var markupModule)
                    && markupModule.GetString() is { Length: > 0 } markupAsked
                )
                {
                    FormMarkupRequested?.Invoke(
                        markupAsked,
                        root.TryGetProperty("project", out var markupOwner) ? markupOwner.GetString() : null
                    );
                }

                return true;

            case "requestFormMarkupVocabulary":
                if (
                    root.TryGetProperty("module", out var vocabularyModule)
                    && vocabularyModule.GetString() is { Length: > 0 } vocabularyAsked
                )
                {
                    FormMarkupVocabularyRequested?.Invoke(
                        vocabularyAsked,
                        root.TryGetProperty("project", out var vocabularyOwner) ? vocabularyOwner.GetString() : null
                    );
                }

                return true;

            case "lintFormMarkup":
                if (
                    root.TryGetProperty("module", out var lintModule)
                    && lintModule.GetString() is { Length: > 0 } lintAsked
                    && root.TryGetProperty("markup", out var lintBody)
                    && lintBody.GetString() is { } lintText
                )
                {
                    FormMarkupLintRequested?.Invoke(
                        lintAsked,
                        root.TryGetProperty("project", out var lintOwner) ? lintOwner.GetString() : null,
                        lintText
                    );
                }

                return true;

            case "applyFormMarkup":
                if (
                    root.TryGetProperty("module", out var applyModule)
                    && applyModule.GetString() is { Length: > 0 } applyAsked
                    && root.TryGetProperty("markup", out var applyBody)
                    && applyBody.GetString() is { } applyText
                )
                {
                    FormMarkupApplyRequested?.Invoke(
                        applyAsked,
                        root.TryGetProperty("project", out var applyOwner) ? applyOwner.GetString() : null,
                        applyText
                    );
                }

                return true;

            case "testsAction":
                if (
                    root.TryGetProperty("action", out var testsVerb)
                    && testsVerb.GetString() is { Length: > 0 } testsAsked
                )
                {
                    TestsActionRequested?.Invoke(
                        testsAsked,
                        root.TryGetProperty("test", out var testsTarget) ? testsTarget.GetString() : null,
                        root.TryGetProperty("file", out var testsFile) ? testsFile.GetString() : null,
                        root.TryGetProperty("tags", out var testsTags) ? testsTags.GetString() : null,
                        root.TryGetProperty("outcomes", out var testsOutcomes) ? testsOutcomes.GetString() : null
                    );
                }

                return true;

            case "requestTags":
                TagsRequested?.Invoke(
                    root.TryGetProperty("refresh", out var tagsRefresh) && tagsRefresh.ValueKind == JsonValueKind.True
                );
                return true;

            case "designerEventStub":
                if (
                    root.TryGetProperty("module", out var stubModule)
                    && stubModule.GetString() is { Length: > 0 } stubAsked
                )
                {
                    DesignerEventStubRequested?.Invoke(
                        stubAsked,
                        root.TryGetProperty("project", out var stubOwner) ? stubOwner.GetString() : null,
                        root.TryGetProperty("control", out var stubControl) ? stubControl.GetString() : null
                    );
                }

                return true;

            case "designerZOrder":
                if (
                    root.TryGetProperty("module", out var zModule)
                    && zModule.GetString() is { Length: > 0 } zAsked
                    && root.TryGetProperty("control", out var zControl)
                    && zControl.GetString() is { Length: > 0 } zNamed
                )
                {
                    DesignerZOrderRequested?.Invoke(
                        zAsked,
                        root.TryGetProperty("project", out var zOwner) ? zOwner.GetString() : null,
                        zNamed,
                        root.TryGetProperty("front", out var zFront) && zFront.ValueKind == JsonValueKind.True
                    );
                }

                return true;

            case "designerSetProperty":
                if (
                    root.TryGetProperty("module", out var setModule)
                    && setModule.GetString() is { Length: > 0 } setAsked
                    && root.TryGetProperty("control", out var setControl)
                    && setControl.GetString() is { Length: > 0 } setNamed
                    && root.TryGetProperty("property", out var setWhich)
                    && setWhich.GetString() is { Length: > 0 } setProperty
                    && root.TryGetProperty("value", out var setTo)
                    && setTo.GetString() is { } setValue
                )
                {
                    DesignerSetPropertyRequested?.Invoke(
                        setAsked,
                        root.TryGetProperty("project", out var setOwner) ? setOwner.GetString() : null,
                        setNamed,
                        setProperty,
                        setValue
                    );
                }

                return true;

            case "designerSelection":
                if (
                    root.TryGetProperty("module", out var selModule)
                    && selModule.GetString() is { Length: > 0 } selAsked
                )
                {
                    DesignerSelectionRequested?.Invoke(
                        selAsked,
                        root.TryGetProperty("project", out var selOwner) ? selOwner.GetString() : null,
                        root.TryGetProperty("control", out var selControl) ? selControl.GetString() : null
                    );
                }

                return true;

            case "designerAutoSize":
                if (
                    root.TryGetProperty("id", out var fitId)
                    && fitId.TryGetInt32(out var fitRequestId)
                    && root.TryGetProperty("module", out var fitModuleElement)
                    && fitModuleElement.GetString() is { Length: > 0 } fitModule
                    && root.TryGetProperty("control", out var fitControlElement)
                    && fitControlElement.GetString() is { Length: > 0 } fitControl
                )
                {
                    var fitProject = root.TryGetProperty("project", out var fitOwner) ? fitOwner.GetString() : null;
                    DesignerAutoSizeRequested?.Invoke(fitRequestId, fitModule, fitProject, fitControl);
                }

                return true;

            case "command":
                if (root.TryGetProperty("name", out var command) && command.GetString() is { Length: > 0 } commandName)
                {
                    CommandRequested?.Invoke(
                        commandName,
                        root.TryGetProperty("project", out var commandProject) ? commandProject.GetString() : null
                    );
                }

                return true;

            case "menu":
                if (PathOf(root) is { } menuPath)
                {
                    MenuRequested?.Invoke(menuPath);
                }

                return true;

            case "menuExecute":
                // An empty path names the bar itself, which can be asked about but not run.
                if (PathOf(root) is { Length: > 0 } executePath)
                {
                    MenuExecuteRequested?.Invoke(executePath);
                }

                return true;

            case "selectComponent":
                if (
                    root.TryGetProperty("name", out var selected)
                    && selected.GetString() is { Length: > 0 } selectedName
                )
                {
                    // The project too: two workbooks each hold a Sheet1.
                    var selectedIn = root.TryGetProperty("project", out var selectedProject)
                        && selectedProject.ValueKind == JsonValueKind.String
                        ? selectedProject.GetString()
                        : null;
                    ComponentSelected?.Invoke(selectedName, selectedIn);
                }

                return true;

            case "closeModule":
                if (root.TryGetProperty("name", out var closing) && closing.GetString() is { Length: > 0 } closingName)
                {
                    var closingProject = root.TryGetProperty("project", out var closingOwner)
                        ? closingOwner.GetString()
                        : null;
                    var closingAction = root.TryGetProperty("action", out var closingChoice)
                        ? closingChoice.GetString()
                        : null;
                    var closingFace = root.TryGetProperty("face", out var closingFacing)
                        ? closingFacing.GetString()
                        : null;
                    ModuleCloseRequested?.Invoke(closingName, closingProject, closingAction, closingFace);
                }

                return true;

            case "updateSettings":
                HandleUpdateSettings(root);
                return true;

            case "insertComponent":
                if (root.TryGetProperty("kind", out var componentKind) && componentKind.TryGetInt32(out var insertKind))
                {
                    var targetProject = root.TryGetProperty("project", out var projectElement)
                        ? projectElement.GetString()
                        : null;

                    ComponentInsertRequested?.Invoke(insertKind, targetProject);
                }

                return true;

            case "hostAction":
                // A quick fix or a menu item the host performs: `command` names it and
                // `arguments` carry what it acts on, as strings (a null is a missing one).
                if (
                    root.TryGetProperty("command", out var hostCommand)
                    && hostCommand.GetString() is { Length: > 0 } hostCommandName
                )
                {
                    var hostArguments = root.TryGetProperty("arguments", out var argumentList)
                        && argumentList.ValueKind == JsonValueKind.Array
                        ? argumentList
                            .EnumerateArray()
                            .Select(one => one.ValueKind == JsonValueKind.String ? one.GetString() : null)
                            .ToArray()
                        : [];
                    HostActionRequested?.Invoke(hostCommandName, hostArguments);
                }

                return true;

            case "removeComponent":
                if (
                    root.TryGetProperty("name", out var doomedName)
                    && doomedName.GetString() is { Length: > 0 } removing
                )
                {
                    var owningProject = root.TryGetProperty("project", out var removeFrom)
                        ? removeFrom.GetString()
                        : null;
                    var exportFirst = root.TryGetProperty("exportFirst", out var exportFlag)
                        && exportFlag.ValueKind == JsonValueKind.True;

                    ComponentRemoveRequested?.Invoke(removing, owningProject, exportFirst);
                }

                return true;

            case "exportComponent":
                if (
                    root.TryGetProperty("name", out var exportNameProp)
                    && exportNameProp.GetString() is { Length: > 0 } exportingName
                )
                {
                    var exportProject = root.TryGetProperty("project", out var exportProjProp)
                        ? exportProjProp.GetString()
                        : null;
                    ComponentExportRequested?.Invoke(exportingName, exportProject);
                }

                return true;

            case "referenceMap":
                if (root.TryGetProperty("id", out var refMapIdProp) && refMapIdProp.TryGetInt32(out var refMapId))
                {
                    var refMapProj = root.TryGetProperty("project", out var refMapProjProp)
                        ? refMapProjProp.GetString()
                        : null;
                    ReferenceMapRequested?.Invoke(refMapId, refMapProj);
                }

                return true;

            case "saveReferenceMap":
                if (
                    root.TryGetProperty("project", out var saveMapProjProp)
                    && saveMapProjProp.GetString() is { Length: > 0 } saveMapProj
                    && root.TryGetProperty("ext", out var saveMapExtProp)
                    && saveMapExtProp.GetString() is { Length: > 0 } saveMapExt
                    && root.TryGetProperty("content", out var saveMapContentProp)
                    && saveMapContentProp.GetString() is { } saveMapContent
                )
                {
                    SaveReferenceMapRequested?.Invoke(saveMapProj, saveMapExt, saveMapContent);
                }

                return true;

            case "dragProjectReferenceMap":
                if (
                    root.TryGetProperty("project", out var dragMapProjProp)
                    && dragMapProjProp.GetString() is { Length: > 0 } dragMapProj
                )
                {
                    ProjectDragReferenceMapRequested?.Invoke(dragMapProj);
                }

                return true;

            case "copyComponentToProject":
                if (
                    root.TryGetProperty("name", out var copyCompProp)
                    && copyCompProp.GetString() is { Length: > 0 } copyCompName
                    && root.TryGetProperty("targetProject", out var copyTargetProp)
                    && copyTargetProp.GetString() is { Length: > 0 } copyTargetProject
                )
                {
                    var copySourceProject = root.TryGetProperty("sourceProject", out var copySourceProp)
                        ? copySourceProp.GetString()
                        : null;
                    ComponentCopyToProjectRequested?.Invoke(copyCompName, copySourceProject, copyTargetProject);
                }

                return true;

            case "dragExportComponent":
                if (
                    root.TryGetProperty("name", out var dragExportProp)
                    && dragExportProp.GetString() is { Length: > 0 } dragExportName
                )
                {
                    var dragProject = root.TryGetProperty("project", out var dragProjProp)
                        ? dragProjProp.GetString()
                        : null;
                    var dragAsText = root.TryGetProperty("asText", out var dragTextFlag)
                        && dragTextFlag.ValueKind == JsonValueKind.True;
                    int? dragLine = root.TryGetProperty("line", out var dragLineProp)
                        && dragLineProp.TryGetInt32(out var parsedDragLine)
                        ? parsedDragLine
                        : null;
                    var dragMember = root.TryGetProperty("member", out var dragMemberProp)
                        && dragMemberProp.ValueKind == JsonValueKind.String
                        ? dragMemberProp.GetString()
                        : null;
                    ComponentDragExportRequested?.Invoke(dragExportName, dragProject, dragAsText, dragLine, dragMember);
                }

                return true;

            case "changes":
                if (root.TryGetProperty("id", out var changesId) && changesId.TryGetInt32(out var changesRequestId))
                {
                    // Everything but the id is the route's own arguments, so the pane and the
                    // xlide api ask the same question in the same words.
                    ChangesRequested?.Invoke(changesRequestId, UnpackRouteArguments(root));
                }

                return true;

            case "api":
                if (root.TryGetProperty("id", out var apiId) && apiId.TryGetInt32(out var apiRequestId))
                {
                    ApiRequested?.Invoke(apiRequestId, UnpackRouteArguments(root));
                }

                return true;

            case "sync":
                if (root.TryGetProperty("id", out var syncId) && syncId.TryGetInt32(out var syncRequestId))
                {
                    // Everything but the id is passed through as the service's own arguments,
                    // so the dialog and the xlide api hand it identical requests.
                    var syncArguments = UnpackRouteArguments(root, excludeBody: true);
                    var syncBody = root.TryGetProperty("body", out var syncBodyElement)
                        ? syncBodyElement.GetString() ?? string.Empty
                        : string.Empty;
                    SyncRequested?.Invoke(syncRequestId, syncArguments, syncBody);
                }

                return true;

            case "scm":
                if (root.TryGetProperty("id", out var scmId) && scmId.TryGetInt32(out var scmRequestId))
                {
                    // The sync message's unpacking: every string field but the id and the
                    // body is the route's own argument, so the pane and the xlide api ask
                    // the same question in the same words.
                    var scmArguments = UnpackRouteArguments(root, excludeBody: true);
                    var scmBody = root.TryGetProperty("body", out var scmBodyElement)
                        ? scmBodyElement.GetString() ?? string.Empty
                        : string.Empty;
                    ScmRequested?.Invoke(scmRequestId, scmArguments, scmBody);
                }

                return true;

            case "powerQuery":
                if (
                    root.TryGetProperty("id", out var pqId)
                    && pqId.ValueKind == JsonValueKind.Number
                    && pqId.TryGetInt32(out var pqRequestId)
                )
                {
                    var pqArguments = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                    foreach (var pqField in root.EnumerateObject())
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

                    var pqBody = root.TryGetProperty("body", out var pqBodyElement)
                        && pqBodyElement.ValueKind == JsonValueKind.String
                        ? pqBodyElement.GetString() ?? string.Empty
                        : string.Empty;
                    PowerQueryRequested?.Invoke(pqRequestId, pqArguments, pqBody);
                }

                return true;

            case "pqModalState":
                if (
                    root.TryGetProperty("open", out var pqModalOpenEl)
                    && pqModalOpenEl.ValueKind is JsonValueKind.True or JsonValueKind.False
                )
                {
                    PowerQueryModalStateChanged?.Invoke(pqModalOpenEl.GetBoolean());
                }

                return true;

            case "pqDirtyState":
                if (
                    root.TryGetProperty("dirty", out var pqDirtyEl)
                    && pqDirtyEl.ValueKind is JsonValueKind.True or JsonValueKind.False
                )
                {
                    PowerQueryDirtyStateChanged?.Invoke(pqDirtyEl.GetBoolean());
                }

                return true;

            case "editProperty":
                if (
                    root.TryGetProperty("component", out var owner)
                    && owner.GetString() is { Length: > 0 } ownerName
                    && root.TryGetProperty("name", out var propertyName)
                    && propertyName.GetString() is { Length: > 0 } property
                    && root.TryGetProperty("value", out var newValue)
                    && newValue.GetString() is { } value
                )
                {
                    PropertyEditRequested?.Invoke(ownerName, property, value);
                }

                return true;

            case "pickPicture":
                if (
                    root.TryGetProperty("component", out var pictureOwner)
                    && pictureOwner.GetString() is { Length: > 0 } pictureOwnerName
                    && root.TryGetProperty("name", out var pictureProperty)
                    && pictureProperty.GetString() is { Length: > 0 } pictureName
                )
                {
                    PicturePickRequested?.Invoke(pictureOwnerName, pictureName);
                }

                return true;

            default:
                return false;
        }
    }

    private void HandleUpdateSettings(JsonElement root)
    {
        // AN ABSENT FIELD MEANS UNCHANGED, not default. Every one of these used to
        // fall back to the shipped value, so a page that posted five of the six
        // settings did not leave the sixth alone - it overwrote it. That is exactly
        // what happened to syncEngine, which the page's own updateSettings never
        // included: changing the indent size reset the developer's chosen planner.
        // The xlide api's settings route already worked this way.
        var held = _settingsAsSent;

        var layout = root.TryGetProperty("blockLayout", out var layoutValue)
            ? layoutValue.GetString() ?? held.BlockLayout
            : held.BlockLayout;
        var continueComment = root.TryGetProperty("continueCommentOnNewline", out var continueValue)
            ? continueValue.ValueKind is not JsonValueKind.False
            : held.ContinueCommentOnNewline;
        var mirrorSpacing = root.TryGetProperty("mirrorCommentSpacing", out var mirrorValue)
            ? mirrorValue.ValueKind is not JsonValueKind.False
            : held.MirrorCommentSpacing;
        var seedExplicit = root.TryGetProperty("insertOptionExplicit", out var seedValue)
            ? seedValue.ValueKind is not JsonValueKind.False
            : held.InsertOptionExplicit;
        var treeFollows = root.TryGetProperty("treeFollowsEditor", out var treeValue)
            ? treeValue.ValueKind is not JsonValueKind.False
            : held.TreeFollowsEditor;
        var indentSize = root.TryGetProperty("formatIndentSize", out var indentValue)
            && indentValue.TryGetInt32(out var asked)
            ? asked
            : held.FormatIndentSize;
        var syncEngine = root.TryGetProperty("syncEngine", out var engineValue)
            && engineValue.ValueKind == JsonValueKind.String
            ? engineValue.GetString() ?? held.SyncEngine
            : held.SyncEngine;
        var snapMode = root.TryGetProperty("designerSnap", out var snapValue)
            && snapValue.ValueKind == JsonValueKind.String
            ? snapValue.GetString() ?? held.DesignerSnap
            : held.DesignerSnap;
        var gridSize = root.TryGetProperty("designerGridSize", out var gridValue)
            && gridValue.TryGetInt32(out var gridAsked)
            ? gridAsked
            : held.DesignerGridSize;
        var explorerView = root.TryGetProperty("explorerView", out var viewValue)
            && viewValue.ValueKind == JsonValueKind.String
            ? viewValue.GetString() ?? held.ExplorerView
            : held.ExplorerView;
        var explorerSort = root.TryGetProperty("explorerSort", out var sortValue)
            && sortValue.ValueKind == JsonValueKind.String
            ? sortValue.GetString() ?? held.ExplorerSort
            : held.ExplorerSort;
        var applyOnSave = root.TryGetProperty("applyAttributesOnSave", out var applyValue)
            ? applyValue.ValueKind is not JsonValueKind.False
            : held.ApplyAttributesOnSave;
        var theme = root.TryGetProperty("theme", out var themeValue) && themeValue.ValueKind == JsonValueKind.String
            ? themeValue.GetString() ?? held.Theme
            : held.Theme;
        var checkForUpdates = root.TryGetProperty("updateCheckOnStart", out var checkValue)
            ? checkValue.ValueKind is not JsonValueKind.False
            : held.UpdateCheckOnStart;
        var codeLens = root.TryGetProperty("codeLens", out var lensValue)
            ? lensValue.ValueKind is not JsonValueKind.False
            : held.CodeLens;
        // Only an outright true turns it on: the mode takes every plain key.
        var vimMode = root.TryGetProperty("vimMode", out var vimValue)
            ? vimValue.ValueKind is JsonValueKind.True
            : held.VimMode;
        var editorFontFamily = root.TryGetProperty("editorFontFamily", out var fontFamilyValue)
            && fontFamilyValue.ValueKind == JsonValueKind.String
            ? fontFamilyValue.GetString() ?? held.EditorFontFamily
            : held.EditorFontFamily;
        var editorZoom = root.TryGetProperty("editorZoom", out var zoomValue)
            && zoomValue.TryGetInt32(out var zoomAsked)
            ? zoomAsked
            : held.EditorZoom;
        var uiFontSize = root.TryGetProperty("uiFontSize", out var uiSizeValue)
            && uiSizeValue.TryGetInt32(out var uiSizeAsked)
            ? uiSizeAsked
            : held.UiFontSize;
        var toolPaneFontSize = root.TryGetProperty("toolPaneFontSize", out var toolPaneSizeValue)
            && toolPaneSizeValue.TryGetInt32(out var toolPaneSizeAsked)
            ? toolPaneSizeAsked
            : held.ToolPaneFontSize;
        var minimap = root.TryGetProperty("minimap", out var minimapValue)
            ? minimapValue.ValueKind is not JsonValueKind.False
            : held.Minimap;
        var outlineAutoExpand = root.TryGetProperty("outlineAutoExpand", out var outlineExpandValue)
            ? outlineExpandValue.ValueKind is not JsonValueKind.False
            : held.OutlineAutoExpand;
        var language = root.TryGetProperty("language", out var languageValue)
            && languageValue.ValueKind == JsonValueKind.String
            ? languageValue.GetString() ?? held.Language
            : held.Language;
        var languageWelcomeDismissed = root.TryGetProperty("languageWelcomeDismissed", out var welcomeValue)
            ? welcomeValue.ValueKind is JsonValueKind.True
            : held.LanguageWelcomeDismissed;
        var ignoredProjects = held.IgnoredProjects;

        if (
            root.TryGetProperty("ignoredProjects", out var ignoredValue)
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
            root.TryGetProperty("toolbarPinnedCommands", out var pinnedValue)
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
            root.TryGetProperty("editorKeybindings", out var keybindingsValue)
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

        var indentGuideStyle = root.TryGetProperty("indentGuideStyle", out var indentGuideValue)
            && indentGuideValue.ValueKind == JsonValueKind.String
            ? indentGuideValue.GetString() ?? held.IndentGuideStyle
            : held.IndentGuideStyle;
        var explorerHideProblemBadges = root.TryGetProperty("explorerHideProblemBadges", out var hideBadgesValue)
            && hideBadgesValue.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? hideBadgesValue.GetBoolean()
            : held.ExplorerHideProblemBadges;
        var hasPinPersonal = root.TryGetProperty("explorerPinPersonalToBottom", out var pinPersonalValue)
            && pinPersonalValue.ValueKind is JsonValueKind.True or JsonValueKind.False;
        var explorerPinPersonalToBottom = hasPinPersonal
            ? pinPersonalValue.GetBoolean()
            : held.ExplorerPinPersonalToBottom;
        var explorerPersonalWorkbookMode = root.TryGetProperty(
            "explorerPersonalWorkbookMode",
            out var personalModeValue
        )
            && personalModeValue.ValueKind == JsonValueKind.String
            ? personalModeValue.GetString() ?? held.ExplorerPersonalWorkbookMode
            : hasPinPersonal
                ? (explorerPinPersonalToBottom ? "pinToBottom" : "noChange")
                : held.ExplorerPersonalWorkbookMode;
        var editorHideTabProblemBadges = root.TryGetProperty("editorHideTabProblemBadges", out var hideTabBadgesValue)
            && hideTabBadgesValue.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? hideTabBadgesValue.GetBoolean()
            : held.EditorHideTabProblemBadges;
        var immediateFreeEditMode = root.TryGetProperty("immediateFreeEditMode", out var freeEditValue)
            && freeEditValue.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? freeEditValue.GetBoolean()
            : held.ImmediateFreeEditMode;
        var smartEnterOmitNextVariable = root.TryGetProperty("smartEnterOmitNextVariable", out var omitNextValue)
            && omitNextValue.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? omitNextValue.GetBoolean()
            : held.SmartEnterOmitNextVariable;
        var smartEnterAutoOnErrorGoto0 = root.TryGetProperty("smartEnterAutoOnErrorGoto0", out var autoGoto0Value)
            && autoGoto0Value.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? autoGoto0Value.GetBoolean()
            : held.SmartEnterAutoOnErrorGoto0;
        var autoAlignAsKeywords = root.TryGetProperty("autoAlignAsKeywords", out var autoAlignAsValue)
            && autoAlignAsValue.ValueKind is JsonValueKind.True or JsonValueKind.False
            ? autoAlignAsValue.GetBoolean()
            : held.AutoAlignAsKeywords;
        var customThemes = held.CustomThemes;

        if (
            root.TryGetProperty("customThemes", out var customThemesValue)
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
    }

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
}
