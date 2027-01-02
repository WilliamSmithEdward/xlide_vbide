using System.Text.Json;
using Xlide.Vbe.Core;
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
                if (root.GetOptionalBoolean("active") is { } recordingActive)
                {
                    HotkeyRecordingChanged?.Invoke(recordingActive);
                }

                return true;

            case "uiStateChanged":
                if (
                    root.GetOptionalString("key") is { } uiStateKey
                    && root.GetOptionalString("value") is { Length: <= 65536 } jsonState
                )
                {
                    var expectedKind = uiStateKey switch
                    {
                        "paneLayout"
                            or "sourceControl"
                            or "editorGroups"
                            or "snippets"
                            or "referencesDialog"
                            or "breakpoints" => "object",
                        "debugInlineValues" => "boolean",
                        "profilerTimeout" => "number",
                        _ => null
                    };

                    if (expectedKind is not null)
                    {
                        using var checkedState = JsonDocument.Parse(jsonState);
                        var kind = checkedState.RootElement.ValueKind;
                        var valid = expectedKind switch
                        {
                            "object" => kind == JsonValueKind.Object,
                            "boolean" => kind is JsonValueKind.True or JsonValueKind.False,
                            "number" => kind == JsonValueKind.Number,
                            _ => false
                        };

                        if (valid)
                        {
                            UiStateChangeRequested?.Invoke(uiStateKey, jsonState);
                        }
                    }
                }

                return true;

            case "themeShown":
                if (root.GetOptionalBoolean("light") is { } isLight)
                {
                    // The name too, since #265: "light", "dark" or a color theme's id.
                    ThemeShown?.Invoke(isLight, root.GetOptionalString("theme"), root.GetOptionalString("ground"));
                }

                return true;

            case "panel":
                if (root.GetNonEmptyString("name") is { } panelName)
                {
                    PanelChanged?.Invoke(panelName, root.GetOptionalBoolean("open") != false);
                }

                return true;

            case "selectCallStackFrame":
                if (root.GetOptionalInt32("index") is { } frameIndex and >= 0)
                {
                    CallStackFrameSelected?.Invoke(frameIndex);
                }

                return true;

            case "evaluate":
                if (root.GetNonEmptyString("text") is { } entered)
                {
                    EvaluateRequested?.Invoke(entered);
                }

                return true;

            case "setLocalValue":
                if (
                    root.GetOptionalInt32("id") is { } localEditId
                    && root.GetNonEmptyString("expression") is { } localExpr
                    && root.GetOptionalString("value") is { } localVal
                )
                {
                    SetLocalValueRequested?.Invoke(localEditId, localExpr, localVal);
                }

                return true;

            case "confirmBreakEditApply":
                BreakEditApplyRequested?.Invoke(
                    root.GetOptionalString("followUp"),
                    root.GetOptionalString("closeModule"),
                    root.GetOptionalString("closeProject")
                );
                return true;

            case "reviewBreakEdit":
                BreakEditReviewRequested?.Invoke();
                return true;

            case "openExternal":
                if (root.GetNonEmptyString("url") is { } addressAsked)
                {
                    ExternalOpenRequested?.Invoke(addressAsked);
                }

                return true;

            case "update":
                if (root.GetNonEmptyString("action") is { } updateAsked)
                {
                    UpdateActionRequested?.Invoke(updateAsked);
                }

                return true;

            case "requestDocument":
                if (root.GetNonEmptyString("module") is { } documentAsked)
                {
                    DocumentRequested?.Invoke(documentAsked, root.GetOptionalString("project"));
                }

                return true;

            case "requestFormMarkup":
                if (root.GetNonEmptyString("module") is { } markupAsked)
                {
                    FormMarkupRequested?.Invoke(markupAsked, root.GetOptionalString("project"));
                }

                return true;

            case "requestFormMarkupVocabulary":
                if (root.GetNonEmptyString("module") is { } vocabularyAsked)
                {
                    FormMarkupVocabularyRequested?.Invoke(vocabularyAsked, root.GetOptionalString("project"));
                }

                return true;

            case "lintFormMarkup":
                if (
                    root.GetNonEmptyString("module") is { } lintAsked
                    && root.GetOptionalString("markup") is { } lintText
                )
                {
                    FormMarkupLintRequested?.Invoke(lintAsked, root.GetOptionalString("project"), lintText);
                }

                return true;

            case "applyFormMarkup":
                if (
                    root.GetNonEmptyString("module") is { } applyAsked
                    && root.GetOptionalString("markup") is { } applyText
                )
                {
                    FormMarkupApplyRequested?.Invoke(applyAsked, root.GetOptionalString("project"), applyText);
                }

                return true;

            case "testsAction":
                if (root.GetNonEmptyString("action") is { } testsAsked)
                {
                    TestsActionRequested?.Invoke(
                        testsAsked,
                        root.GetOptionalString("test"),
                        root.GetOptionalString("file"),
                        root.GetOptionalString("tags"),
                        root.GetOptionalString("outcomes")
                    );
                }

                return true;

            case "requestTags":
                TagsRequested?.Invoke(root.GetBooleanFlag("refresh"));
                return true;

            case "designerEventStub":
                if (root.GetNonEmptyString("module") is { } stubAsked)
                {
                    DesignerEventStubRequested?.Invoke(
                        stubAsked,
                        root.GetOptionalString("project"),
                        root.GetOptionalString("control")
                    );
                }

                return true;

            case "designerZOrder":
                if (root.GetNonEmptyString("module") is { } zAsked && root.GetNonEmptyString("control") is { } zNamed)
                {
                    DesignerZOrderRequested?.Invoke(
                        zAsked,
                        root.GetOptionalString("project"),
                        zNamed,
                        root.GetBooleanFlag("front")
                    );
                }

                return true;

            case "designerSetProperty":
                if (
                    root.GetNonEmptyString("module") is { } setAsked
                    && root.GetNonEmptyString("control") is { } setNamed
                    && root.GetNonEmptyString("property") is { } setProperty
                    && root.GetOptionalString("value") is { } setValue
                )
                {
                    DesignerSetPropertyRequested?.Invoke(
                        setAsked,
                        root.GetOptionalString("project"),
                        setNamed,
                        setProperty,
                        setValue
                    );
                }

                return true;

            case "designerSelection":
                if (root.GetNonEmptyString("module") is { } selAsked)
                {
                    DesignerSelectionRequested?.Invoke(
                        selAsked,
                        root.GetOptionalString("project"),
                        root.GetOptionalString("control")
                    );
                }

                return true;

            case "designerAutoSize":
                if (
                    root.GetOptionalInt32("id") is { } fitRequestId
                    && root.GetNonEmptyString("module") is { } fitModule
                    && root.GetNonEmptyString("control") is { } fitControl
                )
                {
                    DesignerAutoSizeRequested?.Invoke(
                        fitRequestId,
                        fitModule,
                        root.GetOptionalString("project"),
                        fitControl
                    );
                }

                return true;

            case "command":
                if (root.GetNonEmptyString("name") is { } commandName)
                {
                    CommandRequested?.Invoke(commandName, root.GetOptionalString("project"));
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
                if (root.GetNonEmptyString("name") is { } selectedName)
                {
                    // The project too: two workbooks each hold a Sheet1.
                    ComponentSelected?.Invoke(selectedName, root.GetOptionalString("project"));
                }

                return true;

            case "closeModule":
                if (root.GetNonEmptyString("name") is { } closingName)
                {
                    ModuleCloseRequested?.Invoke(
                        closingName,
                        root.GetOptionalString("project"),
                        root.GetOptionalString("action"),
                        root.GetOptionalString("face")
                    );
                }

                return true;

            case "updateSettings":
                HandleUpdateSettings(root);
                return true;

            case "insertComponent":
                if (root.GetOptionalInt32("kind") is { } insertKind)
                {
                    ComponentInsertRequested?.Invoke(insertKind, root.GetOptionalString("project"));
                }

                return true;

            case "hostAction":
                // A quick fix or a menu item the host performs: `command` names it and
                // `arguments` carry what it acts on, as strings (a null is a missing one).
                if (root.GetNonEmptyString("command") is { } hostCommandName)
                {
                    var hostArguments = root.TryGetPropertyOfKind(
                        "arguments",
                        JsonValueKind.Array,
                        out var argumentList
                    )
                        ? argumentList
                            .EnumerateArray()
                            .Select(one => one.ValueKind == JsonValueKind.String ? one.GetString() : null)
                            .ToArray()
                        : [];
                    HostActionRequested?.Invoke(hostCommandName, hostArguments);
                }

                return true;

            case "removeComponent":
                if (root.GetNonEmptyString("name") is { } removing)
                {
                    ComponentRemoveRequested?.Invoke(
                        removing,
                        root.GetOptionalString("project"),
                        root.GetBooleanFlag("exportFirst")
                    );
                }

                return true;

            case "exportComponent":
                if (root.GetNonEmptyString("name") is { } exportingName)
                {
                    ComponentExportRequested?.Invoke(exportingName, root.GetOptionalString("project"));
                }

                return true;

            case "referenceMap":
                if (root.GetOptionalInt32("id") is { } refMapId)
                {
                    ReferenceMapRequested?.Invoke(refMapId, root.GetOptionalString("project"));
                }

                return true;

            case "saveReferenceMap":
                if (
                    root.GetNonEmptyString("project") is { } saveMapProj
                    && root.GetNonEmptyString("ext") is { } saveMapExt
                    && root.GetOptionalString("content") is { } saveMapContent
                )
                {
                    SaveReferenceMapRequested?.Invoke(saveMapProj, saveMapExt, saveMapContent);
                }

                return true;

            case "dragProjectReferenceMap":
                if (root.GetNonEmptyString("project") is { } dragMapProj)
                {
                    ProjectDragReferenceMapRequested?.Invoke(dragMapProj);
                }

                return true;

            case "copyComponentToProject":
                if (
                    root.GetNonEmptyString("name") is { } copyCompName
                    && root.GetNonEmptyString("targetProject") is { } copyTargetProject
                )
                {
                    ComponentCopyToProjectRequested?.Invoke(
                        copyCompName,
                        root.GetOptionalString("sourceProject"),
                        copyTargetProject
                    );
                }

                return true;

            case "dragExportComponent":
                if (root.GetNonEmptyString("name") is { } dragExportName)
                {
                    ComponentDragExportRequested?.Invoke(
                        dragExportName,
                        root.GetOptionalString("project"),
                        root.GetBooleanFlag("asText"),
                        root.GetOptionalInt32("line"),
                        root.GetOptionalString("member")
                    );
                }

                return true;

            case "changes":
                if (root.GetOptionalInt32("id") is { } changesRequestId)
                {
                    // Everything but the id is the route's own arguments, so the pane and the
                    // xlide api ask the same question in the same words.
                    ChangesRequested?.Invoke(changesRequestId, UnpackRouteArguments(root));
                }

                return true;

            case "api":
                if (root.GetOptionalInt32("id") is { } apiRequestId)
                {
                    ApiRequested?.Invoke(apiRequestId, UnpackRouteArguments(root));
                }

                return true;

            case "sync":
                if (root.GetOptionalInt32("id") is { } syncRequestId)
                {
                    // Everything but the id is passed through as the service's own arguments,
                    // so the dialog and the xlide api hand it identical requests.
                    SyncRequested?.Invoke(
                        syncRequestId,
                        UnpackRouteArguments(root, excludeBody: true),
                        root.GetOptionalString("body") ?? string.Empty
                    );
                }

                return true;

            case "scm":
                if (root.GetOptionalInt32("id") is { } scmRequestId)
                {
                    // The sync message's unpacking: every string field but the id and the
                    // body is the route's own argument, so the pane and the xlide api ask
                    // the same question in the same words.
                    ScmRequested?.Invoke(
                        scmRequestId,
                        UnpackRouteArguments(root, excludeBody: true),
                        root.GetOptionalString("body") ?? string.Empty
                    );
                }

                return true;

            case "powerQuery":
                if (root.GetOptionalInt32("id") is { } pqRequestId)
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

                    PowerQueryRequested?.Invoke(
                        pqRequestId,
                        pqArguments,
                        root.GetOptionalString("body") ?? string.Empty
                    );
                }

                return true;

            case "pqModalState":
                if (root.GetOptionalBoolean("open") is { } pqModalOpen)
                {
                    PowerQueryModalStateChanged?.Invoke(pqModalOpen);
                }

                return true;

            case "pqDirtyState":
                if (root.GetOptionalBoolean("dirty") is { } pqDirty)
                {
                    PowerQueryDirtyStateChanged?.Invoke(pqDirty);
                }

                return true;

            case "editProperty":
                if (
                    root.GetNonEmptyString("component") is { } ownerName
                    && root.GetNonEmptyString("name") is { } property
                    && root.GetOptionalString("value") is { } value
                )
                {
                    PropertyEditRequested?.Invoke(ownerName, property, value);
                }

                return true;

            case "pickPicture":
                if (
                    root.GetNonEmptyString("component") is { } pictureOwnerName
                    && root.GetNonEmptyString("name") is { } pictureName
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

        var pinPersonal = root.GetOptionalBoolean("explorerPinPersonalToBottom");
        var explorerPinPersonalToBottom = pinPersonal ?? held.ExplorerPinPersonalToBottom;
        var explorerPersonalWorkbookMode = root.GetOptionalString("explorerPersonalWorkbookMode")
            ?? (pinPersonal.HasValue
                ? (explorerPinPersonalToBottom ? "pinToBottom" : "noChange")
                : held.ExplorerPersonalWorkbookMode);

        var ignoredProjects = ReadStringList(root, "ignoredProjects") ?? held.IgnoredProjects;
        var toolbarPinnedCommands = ReadStringList(root, "toolbarPinnedCommands") ?? held.ToolbarPinnedCommands;
        var hiddenPaneBadges = ReadStringList(root, "hiddenPaneBadges") ?? held.HiddenPaneBadges;

        var editorKeybindings = held.EditorKeybindings;

        if (root.TryGetPropertyOfKind("editorKeybindings", JsonValueKind.Object, out var keybindingsValue))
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

        var customThemes = held.CustomThemes;

        if (root.TryGetPropertyOfKind("customThemes", JsonValueKind.Object, out var customThemesValue))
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

        var codeStyle = held.CodeStyle;
        var hasExplicitCodeStyle = false;

        if (root.TryGetProperty("codeStyle", out var codeStyleValue))
        {
            if (codeStyleValue.ValueKind == JsonValueKind.Null)
            {
                codeStyle = null;
                hasExplicitCodeStyle = true;
            }

            else if (codeStyleValue.ValueKind == JsonValueKind.Object)
            {
                try
                {
                    codeStyle = JsonSerializer.Deserialize(
                        codeStyleValue.GetRawText(),
                        ProductSettingsContext.Default.CodeStyleSettings
                    );
                    hasExplicitCodeStyle = true;
                }

                catch (JsonException)
                {
                    codeStyle = held.CodeStyle;
                }
            }
        }

        var explicitIndent = root.GetOptionalInt32("formatIndentSize");
        var formatIndentSize = explicitIndent
            ?? (hasExplicitCodeStyle && codeStyle is not null
                ? Math.Clamp(codeStyle.IndentWidth, 1, 8)
                : held.FormatIndentSize);

        if (!hasExplicitCodeStyle && explicitIndent.HasValue && codeStyle is not null)
        {
            codeStyle = codeStyle with { IndentWidth = Math.Clamp(explicitIndent.Value, 1, 16) };
        }

        var explicitAutoAlign = root.GetOptionalBoolean("autoAlignAsKeywords");

        if (!hasExplicitCodeStyle && explicitAutoAlign.HasValue && codeStyle is not null)
        {
            codeStyle = ProductSettings.ApplyLegacyAutoAlign(codeStyle, formatIndentSize, explicitAutoAlign.Value);
        }

        var autoAlignAsKeywords = explicitAutoAlign
            ?? (hasExplicitCodeStyle ? ProductSettings.IsLegacyAutoAlignActive(codeStyle) : held.AutoAlignAsKeywords);

        var derivedRuleSettings = hasExplicitCodeStyle && codeStyle is not null
            ? ProductSettings.DeriveRuleSyncedSettings(codeStyle)
            : ((bool InsertOptionExplicit, string DeclareVariablePosition, bool SmartEnterOmitNextVariable)?)null;

        var insertOptionExplicit = root.GetOptionalBoolean("insertOptionExplicit")
            ?? derivedRuleSettings?.InsertOptionExplicit
            ?? held.InsertOptionExplicit;
        var declareVariablePosition = root.GetOptionalString("declareVariablePosition")
            ?? derivedRuleSettings?.DeclareVariablePosition
            ?? held.DeclareVariablePosition;
        var smartEnterOmitNextVariable = root.GetOptionalBoolean("smartEnterOmitNextVariable")
            ?? derivedRuleSettings?.SmartEnterOmitNextVariable
            ?? held.SmartEnterOmitNextVariable;

        // FROM THE HELD RECORD, not from a fresh one. `new ProductSettings { ... }`
        // names eight fields and zeroes the rest, so a page settings change silently
        // wiped everything the dialog does not carry - the developer's api.enabled
        // answer, and the analyzer rule overrides the moment they existed. The same
        // absent-means-unchanged rule as the fields above, applied to the fields the
        // page has never heard of.
        SettingsChangeRequested?.Invoke(
            (held with
            {
                BlockLayout = root.GetOptionalString("blockLayout") ?? held.BlockLayout,
                ContinueCommentOnNewline = root.GetOptionalBoolean("continueCommentOnNewline")
                    ?? held.ContinueCommentOnNewline,
                MirrorCommentSpacing = root.GetOptionalBoolean("mirrorCommentSpacing") ?? held.MirrorCommentSpacing,
                InsertOptionExplicit = insertOptionExplicit,
                TreeFollowsEditor = root.GetOptionalBoolean("treeFollowsEditor") ?? held.TreeFollowsEditor,
                FormatIndentSize = formatIndentSize,
                CodeStyle = codeStyle,
                SyncEngine = root.GetOptionalString("syncEngine") ?? held.SyncEngine,
                DesignerSnap = root.GetOptionalString("designerSnap") ?? held.DesignerSnap,
                DesignerGridSize = root.GetOptionalInt32("designerGridSize") ?? held.DesignerGridSize,
                ExplorerView = root.GetOptionalString("explorerView") ?? held.ExplorerView,
                ExplorerSort = root.GetOptionalString("explorerSort") ?? held.ExplorerSort,
                ApplyAttributesOnSave = root.GetOptionalBoolean("applyAttributesOnSave") ?? held.ApplyAttributesOnSave,
                Theme = root.GetOptionalString("theme") ?? held.Theme,
                UpdateCheckOnStart = root.GetOptionalBoolean("updateCheckOnStart") ?? held.UpdateCheckOnStart,
                CodeLens = root.GetOptionalBoolean("codeLens") ?? held.CodeLens,
                // Only an outright true turns it on: the mode takes every plain key.
                VimMode = root.GetOptionalBoolean("vimMode") ?? held.VimMode,
                EditorFontFamily = root.GetOptionalString("editorFontFamily") ?? held.EditorFontFamily,
                EditorZoom = root.GetOptionalInt32("editorZoom") ?? held.EditorZoom,
                UiFontSize = root.GetOptionalInt32("uiFontSize") ?? held.UiFontSize,
                ToolPaneFontSize = root.GetOptionalInt32("toolPaneFontSize") ?? held.ToolPaneFontSize,
                Minimap = root.GetOptionalBoolean("minimap") ?? held.Minimap,
                HighlightOccurrences = root.GetOptionalBoolean("highlightOccurrences") ?? held.HighlightOccurrences,
                IgnoredProjects = ignoredProjects,
                OutlineAutoExpand = root.GetOptionalBoolean("outlineAutoExpand") ?? held.OutlineAutoExpand,
                Language = root.GetOptionalString("language") ?? held.Language,
                LanguageWelcomeDismissed = root.GetOptionalBoolean("languageWelcomeDismissed")
                    ?? held.LanguageWelcomeDismissed,
                CodeStyleWelcomeDismissed = root.GetOptionalBoolean("codeStyleWelcomeDismissed")
                    ?? held.CodeStyleWelcomeDismissed,
                ToolbarPinnedCommands = toolbarPinnedCommands,
                EditorKeybindings = editorKeybindings,
                IndentGuideStyle = root.GetOptionalString("indentGuideStyle") ?? held.IndentGuideStyle,
                WordNavigation = root.GetOptionalString("wordNavigation") ?? held.WordNavigation,
                HoverPopup = root.GetOptionalString("hoverPopup") ?? held.HoverPopup,
                ExplorerHideProblemBadges = root.GetOptionalBoolean("explorerHideProblemBadges")
                    ?? held.ExplorerHideProblemBadges,
                ExplorerPinPersonalToBottom = explorerPinPersonalToBottom,
                ExplorerPersonalWorkbookMode = explorerPersonalWorkbookMode,
                EditorHideTabProblemBadges = root.GetOptionalBoolean("editorHideTabProblemBadges")
                    ?? held.EditorHideTabProblemBadges,
                ImmediateFreeEditMode = root.GetOptionalBoolean("immediateFreeEditMode") ?? held.ImmediateFreeEditMode,
                SmartEnterOmitNextVariable = smartEnterOmitNextVariable,
                SmartEnterAutoOnErrorGoto0 = root.GetOptionalBoolean("smartEnterAutoOnErrorGoto0")
                    ?? held.SmartEnterAutoOnErrorGoto0,
                AutoAlignAsKeywords = autoAlignAsKeywords,
                DeclareVariablePosition = declareVariablePosition,
                CustomThemes = customThemes,
                HiddenPaneBadges = hiddenPaneBadges,
                ExplorerFolderAutoCollapse = root.GetOptionalString("explorerFolderAutoCollapse")
                    ?? held.ExplorerFolderAutoCollapse,
                ExplorerModuleAutoCollapse = root.GetOptionalString("explorerModuleAutoCollapse")
                    ?? held.ExplorerModuleAutoCollapse,
                CallStackMode = root.GetOptionalString("callStackMode") ?? held.CallStackMode
            }).Normalized()
        );
    }

    private static List<string>? ReadStringList(JsonElement root, string propertyName)
    {
        if (!root.TryGetPropertyOfKind(propertyName, JsonValueKind.Array, out var array))
        {
            return null;
        }

        List<string> items = [];

        foreach (var item in array.EnumerateArray())
        {
            if (item.ValueKind == JsonValueKind.String && item.GetString() is { Length: > 0 } entry)
            {
                items.Add(entry);
            }
        }

        return items;
    }

    /// <summary>
    /// The position chain in a menu message, or null when it is malformed. Positions are one-based
    /// because the editor's collections are.
    /// </summary>
    private static int[]? PathOf(JsonElement message)
    {
        if (!message.TryGetPropertyOfKind("path", JsonValueKind.Array, out var path))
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
