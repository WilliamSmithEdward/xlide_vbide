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
    private string? TryAnswerDebugProjectRoute(ApiServer.ApiRequest request)
    {
        switch (request.Route)
        {
            case "settings":
                {
                    // Read them, or change one without restating the rest.
                    //
                    // The page's own update takes the WHOLE settings object, so changing one thing
                    // from a harness meant spelling out all seven and getting a default wrong in the
                    // process. Here a caller names what it wants changed and everything else stands.
                    var settings = _settings;

                    if (request.Query.Count > 0)
                    {
                        // The current value is the fallback, which is what "name what you want
                        // changed and everything else stands" means when a value cannot be read.
                        bool Flag(string name, bool current) => AddInSession.Flag(request, name, current);

                        var nextIndentSize = request.Query.TryGetValue("formatIndentSize", out var indent)
                            && int.TryParse(indent, out var asked)
                            ? asked
                            : settings.FormatIndentSize;

                        var nextCodeStyle = settings.CodeStyle;

                        var hasExplicitCodeStyle = false;

                        if (request.Query.TryGetValue("codeStyle", out var codeStyleRaw))
                        {
                            var payload = string.Equals(codeStyleRaw, "body", StringComparison.OrdinalIgnoreCase)
                                ? request.Body
                                : codeStyleRaw;

                            if (
                                string.IsNullOrWhiteSpace(payload)
                                || string.Equals(payload, "null", StringComparison.OrdinalIgnoreCase)
                            )
                            {
                                nextCodeStyle = null;
                                hasExplicitCodeStyle = true;
                            }

                            else
                            {
                                try
                                {
                                    nextCodeStyle = JsonSerializer.Deserialize(
                                        payload,
                                        ProductSettingsContext.Default.CodeStyleSettings
                                    );
                                    hasExplicitCodeStyle = true;

                                    if (nextCodeStyle is not null && !request.Query.ContainsKey("formatIndentSize"))
                                    {
                                        nextIndentSize = Math.Clamp(nextCodeStyle.IndentWidth, 1, 8);
                                    }
                                }

                                catch (JsonException)
                                {
                                    // Keep current CodeStyle when query JSON is malformed.
                                }
                            }
                        }

                        else if (request.Query.TryGetValue("codeStylePreset", out var presetName))
                        {
                            var baseCs = nextCodeStyle
                                ?? ProductSettings.CreateMigratedCodeStyle(
                                    nextIndentSize,
                                    settings.AutoAlignAsKeywords
                                );
                            var trimmedPreset = presetName.Trim();
                            var isFull = string.Equals(trimmedPreset, "full", StringComparison.OrdinalIgnoreCase)
                                || string.Equals(trimmedPreset, "author", StringComparison.OrdinalIgnoreCase);
                            nextCodeStyle = baseCs with
                            {
                                Preset = presetName,
                                LineEnding = isFull ? "crlf" : "auto",
                                Hosts = isFull ? ["excel", "word", "powerpoint", "access"] : ["excel"],
                                Rules = null
                            };
                            hasExplicitCodeStyle = true;
                        }

                        else if (request.Query.ContainsKey("formatIndentSize") && nextCodeStyle is not null)
                        {
                            nextCodeStyle = nextCodeStyle with { IndentWidth = Math.Clamp(nextIndentSize, 1, 16) };
                        }

                        if (request.Query.ContainsKey("codeStyleEnabled"))
                        {
                            var baseCs = nextCodeStyle
                                ?? ProductSettings.CreateMigratedCodeStyle(
                                    nextIndentSize,
                                    settings.AutoAlignAsKeywords
                                );
                            nextCodeStyle = baseCs with { Enabled = Flag("codeStyleEnabled", baseCs.Enabled) };
                            hasExplicitCodeStyle = true;
                        }

                        if (
                            request.Query.ContainsKey("codeStyleFormatOnSave")
                            || request.Query.ContainsKey("codeStyleOnLineCommit")
                            || request.Query.ContainsKey("codeStyleOnQuickFix")
                            || request.Query.ContainsKey("codeStyleLineCommitRules")
                            || request.Query.ContainsKey("codeStyleSaveRules")
                            || request.Query.ContainsKey("codeStyleProblemRules")
                        )
                        {
                            var baseCs = nextCodeStyle
                                ?? ProductSettings.CreateMigratedCodeStyle(
                                    nextIndentSize,
                                    settings.AutoAlignAsKeywords
                                );
                            var baseAuto = baseCs.AutoStyle ?? new CodeStyleAutoStyleSettings();
                            var nextCommitRules = baseAuto.LineCommitRules;
                            var nextSaveRules = baseAuto.SaveRules;
                            var nextProblemRules = baseAuto.ProblemRules;

                            if (request.Query.TryGetValue("codeStyleLineCommitRules", out var commitRaw))
                            {
                                nextCommitRules = string.IsNullOrWhiteSpace(commitRaw)
                                    ? []
                                    :
                                    [
                                        .. commitRaw.Split(
                                            [',', ';'],
                                            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                        )
                                    ];
                            }

                            if (request.Query.TryGetValue("codeStyleSaveRules", out var saveRaw))
                            {
                                nextSaveRules = string.IsNullOrWhiteSpace(saveRaw)
                                    ? []
                                    :
                                    [
                                        .. saveRaw.Split(
                                            [',', ';'],
                                            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                        )
                                    ];
                            }

                            if (request.Query.TryGetValue("codeStyleProblemRules", out var probRaw))
                            {
                                nextProblemRules = string.IsNullOrWhiteSpace(probRaw)
                                    ? []
                                    :
                                    [
                                        .. probRaw.Split(
                                            [',', ';'],
                                            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                        )
                                    ];
                            }

                            var nextFormatOnSave = request.Query.ContainsKey("codeStyleFormatOnSave")
                                ? Flag("codeStyleFormatOnSave", baseAuto.FormatOnSave)
                                : request.Query.ContainsKey("codeStyleSaveRules")
                                    ? (nextSaveRules?.Count ?? 0) > 0
                                    : baseAuto.FormatOnSave;

                            if (
                                request.Query.ContainsKey("codeStyleFormatOnSave")
                                && !request.Query.ContainsKey("codeStyleSaveRules")
                            )
                            {
                                nextSaveRules = nextFormatOnSave ? [.. ProductSettings.AllFixableCodeStyleRules] : [];
                            }

                            var nextOnLineCommit = request.Query.ContainsKey("codeStyleOnLineCommit")
                                ? Flag("codeStyleOnLineCommit", baseAuto.OnLineCommit)
                                : request.Query.ContainsKey("codeStyleLineCommitRules")
                                    ? (nextCommitRules?.Count ?? 0) > 0
                                    : baseAuto.OnLineCommit;

                            nextCodeStyle = baseCs with
                            {
                                SchemaVersion = ProductSettings.CurrentCodeStyleSchemaVersion,
                                AutoStyle = baseAuto with
                                {
                                    FormatOnSave = nextFormatOnSave,
                                    OnLineCommit = nextOnLineCommit,
                                    OnQuickFix = Flag("codeStyleOnQuickFix", baseAuto.OnQuickFix),
                                    LineCommitRules = nextCommitRules,
                                    SaveRules = nextSaveRules,
                                    ProblemRules = nextProblemRules
                                }
                            };
                            hasExplicitCodeStyle = true;
                        }

                        var hasExplicitAutoAlign = request.Query.ContainsKey("autoAlignAsKeywords");
                        var nextAutoAlign = hasExplicitAutoAlign
                            ? Flag("autoAlignAsKeywords", settings.AutoAlignAsKeywords)
                            : hasExplicitCodeStyle
                                ? ProductSettings.IsLegacyAutoAlignActive(nextCodeStyle)
                                : settings.AutoAlignAsKeywords;

                        if (hasExplicitAutoAlign && !hasExplicitCodeStyle && nextCodeStyle is not null)
                        {
                            nextCodeStyle = ProductSettings.ApplyLegacyAutoAlign(
                                nextCodeStyle,
                                nextIndentSize,
                                nextAutoAlign
                            );
                        }

                        var derivedRuleSettings = hasExplicitCodeStyle && nextCodeStyle is not null
                            ? ProductSettings.DeriveRuleSyncedSettings(nextCodeStyle)
                            : ((
                                bool InsertOptionExplicit,
                                string DeclareVariablePosition,
                                bool SmartEnterOmitNextVariable
                            )?)null;

                        var nextInsertOptionExplicit = request.Query.ContainsKey("insertOptionExplicit")
                            ? Flag("insertOptionExplicit", settings.InsertOptionExplicit)
                            : derivedRuleSettings?.InsertOptionExplicit ?? settings.InsertOptionExplicit;

                        var nextDeclareVariablePosition = request.Query.TryGetValue(
                            "declareVariablePosition",
                            out var declareVarPos
                        )
                            ? declareVarPos
                            : derivedRuleSettings?.DeclareVariablePosition ?? settings.DeclareVariablePosition;

                        var nextSmartEnterOmitNextVariable = request.Query.ContainsKey("smartEnterOmitNextVariable")
                            ? Flag("smartEnterOmitNextVariable", settings.SmartEnterOmitNextVariable)
                            : derivedRuleSettings?.SmartEnterOmitNextVariable ?? settings.SmartEnterOmitNextVariable;

                        // FROM THE CURRENT RECORD, not a fresh one: `new ProductSettings { ... }`
                        // names the queryable fields and zeroes the rest, so changing the indent
                        // size over the door wiped the developer's api.enabled answer and the
                        // analyzer rule overrides. Same absent-means-unchanged rule as the page's
                        // updateSettings, same fix.
                        settings = (settings with
                        {
                            BlockLayout = request.Query.TryGetValue("blockLayout", out var layout)
                                ? layout
                                : settings.BlockLayout,
                            ContinueCommentOnNewline = Flag(
                                "continueCommentOnNewline",
                                settings.ContinueCommentOnNewline
                            ),
                            MirrorCommentSpacing = Flag("mirrorCommentSpacing", settings.MirrorCommentSpacing),
                            InsertOptionExplicit = nextInsertOptionExplicit,
                            TreeFollowsEditor = Flag("treeFollowsEditor", settings.TreeFollowsEditor),
                            FormatIndentSize = nextIndentSize,
                            CodeStyle = nextCodeStyle,
                            SyncEngine = request.Query.TryGetValue("syncEngine", out var planner)
                                ? planner
                                : settings.SyncEngine,
                            DesignerSnap = request.Query.TryGetValue("designerSnap", out var snapMode)
                                ? snapMode
                                : settings.DesignerSnap,
                            DesignerGridSize = request.Query.TryGetValue("designerGridSize", out var grid)
                                && int.TryParse(grid, out var gridAsked)
                                ? gridAsked
                                : settings.DesignerGridSize,
                            ExplorerView = request.Query.TryGetValue("explorerView", out var view)
                                ? view
                                : settings.ExplorerView,
                            ExplorerSort = request.Query.TryGetValue("explorerSort", out var sort)
                                ? sort
                                : settings.ExplorerSort,
                            ApplyAttributesOnSave = Flag("applyAttributesOnSave", settings.ApplyAttributesOnSave),
                            Theme = request.Query.TryGetValue("theme", out var theme) ? theme : settings.Theme,
                            UpdateCheckOnStart = Flag("updateCheckOnStart", settings.UpdateCheckOnStart),
                            CodeLens = Flag("codeLens", settings.CodeLens),
                            VimMode = Flag("vimMode", settings.VimMode),
                            EditorFontFamily = request.Query.TryGetValue("editorFontFamily", out var fontFamily)
                                ? fontFamily
                                : settings.EditorFontFamily,
                            ToolbarPinnedCommands = request.Query.TryGetValue(
                                "toolbarPinnedCommands",
                                out var pinnedRaw
                            )
                                ? (string.IsNullOrWhiteSpace(pinnedRaw)
                                    ? null
                                    : pinnedRaw
                                        .Split(
                                            [',', ';'],
                                            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                        )
                                        .ToList())
                                : settings.ToolbarPinnedCommands,
                            EditorKeybindings = request.Query.TryGetValue("editorKeybindings", out var keybindingsRaw)
                                ? (string.IsNullOrWhiteSpace(keybindingsRaw)
                                    ? null
                                    : ParseKeybindingsQuery(keybindingsRaw))
                                : settings.EditorKeybindings,
                            IndentGuideStyle = request.Query.TryGetValue("indentGuideStyle", out var indentGuide)
                                ? indentGuide
                                : settings.IndentGuideStyle,
                            WordNavigation = request.Query.TryGetValue("wordNavigation", out var wordNav)
                                ? wordNav
                                : settings.WordNavigation,
                            HoverPopup = request.Query.TryGetValue("hoverPopup", out var hoverPopup)
                                ? hoverPopup
                                : settings.HoverPopup,
                            ExplorerHideProblemBadges = Flag(
                                "explorerHideProblemBadges",
                                settings.ExplorerHideProblemBadges
                            ),
                            ExplorerPinPersonalToBottom = Flag(
                                "explorerPinPersonalToBottom",
                                settings.ExplorerPinPersonalToBottom
                            ),
                            ExplorerPersonalWorkbookMode = request.Query.TryGetValue(
                                "explorerPersonalWorkbookMode",
                                out var personalMode
                            )
                                ? personalMode
                                : request.Query.ContainsKey("explorerPinPersonalToBottom")
                                    ? (Flag("explorerPinPersonalToBottom", settings.ExplorerPinPersonalToBottom)
                                        ? "pinToBottom"
                                        : "noChange")
                                    : settings.ExplorerPersonalWorkbookMode,
                            EditorHideTabProblemBadges = Flag(
                                "editorHideTabProblemBadges",
                                settings.EditorHideTabProblemBadges
                            ),
                            HiddenPaneBadges = request.Query.TryGetValue("hiddenPaneBadges", out var hiddenBadgesRaw)
                                ? (string.IsNullOrWhiteSpace(hiddenBadgesRaw)
                                    ? null
                                    : hiddenBadgesRaw
                                        .Split(
                                            [',', ';'],
                                            StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                        )
                                        .ToList())
                                : settings.HiddenPaneBadges,
                            ImmediateFreeEditMode = Flag("immediateFreeEditMode", settings.ImmediateFreeEditMode),
                            SmartEnterOmitNextVariable = nextSmartEnterOmitNextVariable,
                            SmartEnterAutoOnErrorGoto0 = Flag(
                                "smartEnterAutoOnErrorGoto0",
                                settings.SmartEnterAutoOnErrorGoto0
                            ),
                            AutoAlignAsKeywords = nextAutoAlign,
                            DeclareVariablePosition = nextDeclareVariablePosition,
                            ExplorerFolderAutoCollapse = request.Query.TryGetValue(
                                "explorerFolderAutoCollapse",
                                out var folderCollapse
                            )
                                ? folderCollapse
                                : settings.ExplorerFolderAutoCollapse,
                            ExplorerModuleAutoCollapse = request.Query.TryGetValue(
                                "explorerModuleAutoCollapse",
                                out var moduleCollapse
                            )
                                ? moduleCollapse
                                : settings.ExplorerModuleAutoCollapse,
                            CallStackMode = request.Query.TryGetValue("callStackMode", out var callStackMode)
                                ? callStackMode
                                : settings.CallStackMode,
                            EditorZoom = request.Query.TryGetValue("editorZoom", out var zoom)
                                && int.TryParse(zoom, out var zoomAsked)
                                ? zoomAsked
                                : settings.EditorZoom,
                            UiFontSize = request.Query.TryGetValue("uiFontSize", out var uiSize)
                                && int.TryParse(uiSize, out var uiSizeAsked)
                                ? uiSizeAsked
                                : settings.UiFontSize,
                            ToolPaneFontSize = request.Query.TryGetValue("toolPaneFontSize", out var toolPaneSize)
                                && int.TryParse(toolPaneSize, out var toolPaneSizeAsked)
                                ? toolPaneSizeAsked
                                : settings.ToolPaneFontSize,
                            Minimap = Flag("minimap", settings.Minimap),
                            HighlightOccurrences = Flag("highlightOccurrences", settings.HighlightOccurrences),
                            IgnoredProjects = request.Query.TryGetValue("ignoredProjects", out var ignoredRaw)
                                ?
                                [
                                    .. ignoredRaw.Split(
                                        [';', '\n'],
                                        StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                                    )
                                ]
                                : settings.IgnoredProjects,
                            OutlineAutoExpand = Flag("outlineAutoExpand", settings.OutlineAutoExpand),
                            Language = request.Query.TryGetValue("language", out var language)
                                ? language
                                : settings.Language,
                            LanguageWelcomeDismissed = Flag(
                                "languageWelcomeDismissed",
                                settings.LanguageWelcomeDismissed
                            ),
                            CodeStyleWelcomeDismissed = Flag(
                                "codeStyleWelcomeDismissed",
                                settings.CodeStyleWelcomeDismissed
                            )
                        }).Normalized();

                        OnSettingsChanged(settings);
                        settings = _settings;
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugSettingsReply(
                            settings.BlockLayout,
                            settings.ContinueCommentOnNewline,
                            settings.MirrorCommentSpacing,
                            settings.InsertOptionExplicit,
                            settings.TreeFollowsEditor,
                            settings.FormatIndentSize,
                            settings.SyncEngine,
                            settings.DesignerSnap,
                            settings.DesignerGridSize,
                            settings.ExplorerView,
                            settings.ApplyAttributesOnSave,
                            settings.ExplorerSort,
                            settings.Theme,
                            settings.UpdateCheckOnStart,
                            settings.CodeLens,
                            settings.VimMode,
                            settings.EditorZoom,
                            settings.UiFontSize,
                            settings.ToolPaneFontSize,
                            settings.Minimap,
                            settings.IgnoredProjects?.ToArray() ?? [],
                            settings.OutlineAutoExpand,
                            settings.Language,
                            settings.LanguageWelcomeDismissed,
                            DetectHostUiLanguage(),
                            settings.EditorFontFamily,
                            Interop.SystemFonts.InstalledMonospace(),
                            settings.ToolbarPinnedCommands?.ToArray() ?? [],
                            settings.EditorKeybindings ?? new(StringComparer.Ordinal),
                            settings.IndentGuideStyle,
                            settings.ExplorerHideProblemBadges,
                            settings.ExplorerPinPersonalToBottom,
                            settings.ExplorerPersonalWorkbookMode ?? "pinToBottom",
                            settings.EditorHideTabProblemBadges,
                            settings.ImmediateFreeEditMode,
                            settings.SmartEnterOmitNextVariable,
                            settings.SmartEnterAutoOnErrorGoto0,
                            settings.AutoAlignAsKeywords,
                            settings.DeclareVariablePosition,
                            settings.CustomThemes ?? new(StringComparer.Ordinal),
                            settings.HiddenPaneBadges?.ToArray() ?? [],
                            settings.ExplorerFolderAutoCollapse ?? "keepOpen",
                            settings.ExplorerModuleAutoCollapse ?? "always",
                            settings.CallStackMode ?? "current",
                            settings.CodeStyle,
                            settings.CodeStyleWelcomeDismissed,
                            settings.HighlightOccurrences,
                            settings.WordNavigation ?? "wordStart",
                            settings.HoverPopup ?? "always"
                        ),
                        DebugJsonContext.Default.DebugSettingsReply
                    );
                }

            /*
             * EVERY open workbook, which nothing could ask for.
             *
             * `project` answers about ONE: the one named, or the active one. With two workbooks
             * open there was no way to discover the other's name from the host at all, so a probe
             * either knew it in advance or asked the page's tree, which is the surface's view
             * rather than the object model's. The language suite failed exactly there: it asked
             * `project()`, got whichever workbook happened to be active, and looked for its own
             * fixture's module inside the other one.
             *
             * That matters more here than in most products. Two workbooks holding a module of the
             * same name is a designed case, and three separate defects have lived in it. A suite
             * that cannot name the workbook it means cannot test any of them.
             *
             * The plural of a noun, beside its singular, the way `breakpoints` sits beside
             * `breakpoint`. Cheap on purpose: names and counts, not contents. Ask `project` for
             * what is inside one.
             */
            case "projects":
                {
                    var found = new List<DebugProjectRow>();

                    using (var projects = _editor.GetObject("VBProjects"))
                    {
                        var count = projects?.GetInt32("Count") ?? 0;

                        for (var i = 1; i <= count; i++)
                        {
                            try
                            {
                                using var project = projects!.GetItem(i);

                                if (project is null)
                                {
                                    continue;
                                }

                                var identity = ProjectReader.Identity(project);
                                var display = WorkbookDisplayName(project);

                                // Components counted rather than listed; ForEachRealComponent keeps
                                // the scratch module out of the count and contains an unreadable
                                // entry to itself - this copy's hand-rolled walk sat inside the try
                                // wrapping the whole project, so one bad component dropped the
                                // entire project from the reply.
                                var components = 0;
                                ForEachRealComponent(project, (_, _) => components++);

                                found.Add(
                                    new DebugProjectRow(
                                        display ?? identity.Id,
                                        identity.Id,
                                        components,
                                        string.Equals(
                                            DisplayFromProjectId(_shownProject),
                                            display,
                                            StringComparison.OrdinalIgnoreCase
                                        )
                                    )
                                );
                            }

                            catch (Exception ex)
                            {
                                Log.Info($"projects: entry {i} could not be read ({ex.GetType().Name})");
                            }
                        }
                    }

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugProjectsReply([.. found]),
                        DebugJsonContext.Default.DebugProjectsReply
                    );
                }

            case "file" when request.Query.TryGetValue("action", out var fileAction)
                && string.Equals(fileAction, "close", StringComparison.OrdinalIgnoreCase):
                {
                    /*
                     * THE ONE SAFE WAY TO CLOSE A WORKBOOK FROM OUTSIDE. The immediate window used
                     * to be the only route with the reach, and it is the one route that cannot
                     * survive the gesture: its line runs as a procedure IN the active project, so
                     * closing that project's workbook tears the code out from under itself and the
                     * editor dies with it - measured 2026-08-28, one try, one dead Excel (#13). The
                     * evaluator refuses those lines now and points here. This close is a plain COM
                     * call on the host thread with no VBA running, which is exactly the state the
                     * teardown is safe in.
                     *
                     * `saveChanges` is REQUIRED and explicit - the native close asks the developer
                     * this exact question, and a route that picked silently would either lose work
                     * or write a file nobody asked for. NOT named `keep`: this door reserves that
                     * word for dialog protection on every request. A DESIGNATED DEVIATION from the
                     * prompt itself: the caller answers the question in the request instead of
                     * meeting the dialog, which is what makes the route drivable at all. saveChanges
                     * on a never-saved workbook raises the host's own Save As, which the door's
                     * dialog watch then handles like any dialog this door raised.
                     */
                    request.Query.TryGetValue("project", out var closeTarget);

                    if (closeTarget is not { Length: > 0 })
                    {
                        return HostError(
                            "file?action=close needs project=<name>; " + "a close aimed at nothing closes nothing"
                        );
                    }

                    if (
                        !(request.Query.TryGetValue("saveChanges", out var saveWord)
                            && saveWord is "0" or "1" or "true" or "false")
                    )
                    {
                        return HostError(
                            "file?action=close needs saveChanges=0|1 - the same "
                                + "question the native close asks, answered in the request"
                        );
                    }

                    var closeId = ProjectIdFromDisplay(closeTarget);
                    var closeDisplay = closeId is null ? null : DisplayFromProjectId(closeId);
                    using var book = closeDisplay is null ? null : FindWorkbookByDisplay(closeDisplay);

                    if (book is null)
                    {
                        return HostError(
                            $"no open workbook answers to '{closeTarget}'. "
                                + $"Open: {string.Join(", ", _projectNames.Values)}"
                        );
                    }

                    // Word Document.Close takes WdSaveOptions (-1 = wdSaveChanges, 0 = wdDoNotSaveChanges);
                    // Excel Workbook.Close takes a boolean (1/0).
                    var saveIt = saveWord is "1" or "true";
                    var saveArg = saveIt ? (Engine.HostApp.Name == "word" ? -1 : 1) : 0;

                    if (saveIt)
                    {
                        _editorSurface?.FlushEdits();
                    }

                    else
                    {
                        _editorSurface?.DiscardProjectEdits(closeDisplay);
                    }

                    using (HoldCodePanes())
                    {
                        book.Invoke("Close", saveArg);
                    }

                    Log.Info($"workbook: closed {closeDisplay}, changes {(saveIt ? "saved" : "discarded")}");
                    WatchOpenProjects();
                    PublishModules();

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugFileReply(true, closeDisplay!, saveIt),
                        DebugJsonContext.Default.DebugFileReply
                    );
                }

            case "project":
                {
                    // What is actually THERE, as opposed to what the surface is showing.
                    //
                    // This is the question a fixture asks twice - once to build and once to check -
                    // and it was the last one that could only be answered by reaching in through
                    // `Workbook.VBProject`, which needs the trust setting. Answered from inside, where
                    // the add-in already is.
                    request.Query.TryGetValue("project", out var wantedProject);

                    if (string.IsNullOrEmpty(wantedProject))
                    {
                        request.Query.TryGetValue("name", out wantedProject);
                    }

                    // A NAMED workbook that does not resolve is refused rather than answered about the
                    // active one. This route is how a fixture asks "what is in this workbook", twice,
                    // and answering about a different one is how a fixture check passes against the
                    // wrong project.
                    if (
                        ResolveNamedProject(wantedProject, out var projectUnknown) is null && projectUnknown is not null
                    )
                    {
                        return HostError(projectUnknown);
                    }

                    using var project = !string.IsNullOrEmpty(wantedProject)
                        ? FindProjectByDisplayName(wantedProject)
                        : FindProjectByDisplayName(_shownProject) ?? _editor.GetObject("ActiveVBProject");

                    if (project is null)
                    {
                        return !string.IsNullOrEmpty(wantedProject)
                            ? HostError($"no open workbook answers to '{wantedProject}'")
                            : HostError("no VBA project is active");
                    }

                    var rows = new List<DebugComponentRow>();

                    // The saved document's attribute headers, which is the only place the
                    // default-instance flag can be read from - and therefore the only way a caller
                    // can see why the analyzer did or did not report a bare class name. Read once
                    // for the whole walk; null throughout for a project never saved.
                    var savedHeaders = Xlide.Vbe.Core.Vba.SavedModules.For(Engine.ProjectReader.SavedPathOf(project));
                    var projectIdentity = ProjectReader.Identity(project).Id;

                    // A pane exists once the module has been LOOKED at. Reading CodePane would
                    // create one, which would make asking the question change the answer, so this
                    // asks the open list instead.
                    //
                    // ONCE, before the walk. It was read inside it, a whole pass over the editor's
                    // panes for every component: 112 components with their panes open held the host
                    // thread past the three seconds a request waits, every time, so a project that
                    // size could not be read at all (the chaos walk, 2026-12-04). And BY PROJECT: a
                    // module of the same name open in another workbook is not this one open.
                    var projectDisplay = DisplayFromProjectId(projectIdentity);
                    var openHere = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                    foreach (var pane in ReadOpenModules() ?? [])
                    {
                        if (
                            pane.Project is null
                                || string.Equals(pane.Project, projectDisplay, StringComparison.OrdinalIgnoreCase)
                        )
                        {
                            openHere.Add(pane.Name);
                        }
                    }

                    ForEachRealComponent(
                        project,
                        (component, name) =>
                        {
                            var type = component.GetInt32("Type");
                            using var code = component.GetObject("CodeModule");
                            var open = openHere.Contains(name);

                            rows.Add(
                                new DebugComponentRow(
                                    name,
                                    ComponentKind(type),
                                    type,
                                    code?.GetInt32("CountOfLines") ?? 0,
                                    open,
                                    // Asked for a CLASS and nothing else, exactly as the seed asks it: a
                                    // document and a form have a default instance by their kind and a
                                    // standard module cannot have one, so the flag is only ever consulted
                                    // here, and answering it for the others would invite reading it as one.
                                    type
                                        == 2
                                        ? savedHeaders?.PredeclaredIdOf(name)
                                        : null,
                                    // The folder its annotation names, the same answer the tree draws (#23).
                                    FolderOf(projectIdentity, component, name),
                                    // What the seed calls a document module's object, from the same cache.
                                    type
                                        == 100
                                        ? ProjectReader.DocumentTypeOf(projectIdentity, name, component)
                                        : null
                                )
                            );
                        }
                    );

                    // The identity of the project THIS REPLY DESCRIBES, read off that project.
                    //
                    // It used to be DisplayFromProjectId(_shownProject) - the workbook the surface
                    // happened to be showing - so asking about the second workbook answered with the
                    // second workbook's components under the FIRST workbook's id. The reply
                    // contradicted itself, and a caller doing the obvious thing (read `projectId`,
                    // pass it to `pane` or `module`) was then addressing the wrong workbook while
                    // holding a reply that looked right.
                    //
                    // That is why the two-workbook state could never be set up from a script, which
                    // is why every defect in this class - navigation, tab labels, breakpoints - had
                    // to be found by hand (2026-08-07).
                    // Through DisplayFromProjectId, so the shape is unchanged: the field carries the
                    // workbook FILE NAME, which is the form every route's `project=` argument takes.
                    // The raw identity is a full path, and handing that back would fix the wrong
                    // project only to make the value unusable.
                    var identity = ProjectReader.Identity(project);
                    var references = ProjectReader.ReferencesOf(project, out var referencesComplete);

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugProjectReply(
                            project.GetString("Name") ?? string.Empty,
                            DisplayFromProjectId(identity.Id),
                            project.GetInt32("Mode"),
                            [.. rows],
                            // The seed's own reader, not a second walk: what a caller is shown here
                            // is what the analyzer was told, which is the only version of this fact
                            // worth having when the question is why a finding is on screen.
                            [
                                .. references.Select(
                                    one => new DebugReferenceRow(
                                        one.Name,
                                        one.LibraryId,
                                        one.Broken,
                                        one.IsProject,
                                        one.IsProject && one.FullPath.Length > 0 ? one.FullPath : null
                                    )
                                )
                            ],
                            referencesComplete
                        ),
                        DebugJsonContext.Default.DebugProjectReply
                    );
                }

            case "documents":
                {
                    // What the surface actually HOLDS, as opposed to what the strip draws. A module
                    // with a tab and no text is the state most of a workspace is in, and it is what
                    // an empty peek window and a blank pane both turned out to be.
                    var rows = _editorSurface?.DocumentTable
                        .Select(
                            row => new DebugDocumentRow(row.Module, row.Project, row.Lines, row.Unwritten, row.Active)
                        )
                        .ToArray()
                        ?? [];

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugDocumentsReply(rows, _editorSurface?.Module),
                        DebugJsonContext.Default.DebugDocumentsReply
                    );
                }

            case "command" when request.Query.TryGetValue("name", out var name) && name.Length > 0:
                {
                    var command = VbeCommands.ForName(name);

                    if (command == 0)
                    {
                        return HostError($"unknown command name {name}");
                    }

                    var forceEditorCaret = string.Equals(name, "addWatchAtCursor", StringComparison.Ordinal);
                    var outcome = ExecuteEditorCommand(command, forceEditorCaret: forceEditorCaret);
                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugCommandReply(outcome.Ran, command, outcome.Detail),
                        DebugJsonContext.Default.DebugCommandReply
                    );
                }

            case "breakpoint" when request.Query.TryGetValue("module", out var module)
                && module.Length > 0
                && request.Query.TryGetValue("line", out var lineText)
                && int.TryParse(lineText, out var breakLine)
                && breakLine >= 1:
                {
                    // The same manner a person uses: go to the line, toggle there. This is what
                    // makes break mode a harness-reachable state, the regression net the
                    // debugger milestone needs before it starts.
                    //
                    // state=on|off makes it IDEMPOTENT, which is what a script wants: the bare
                    // toggle cost a live run its breakpoint when a retry cleared what the first
                    // call had set (2026-08-06). Without the argument it still toggles, the way
                    // the key does.
                    request.Query.TryGetValue("project", out var project);
                    request.Query.TryGetValue("state", out var wanted);

                    // A NAVIGATION THAT DID NOT ARRIVE MUST NOT BE TOGGLED OVER. Everything below
                    // reads and writes "the shown module", which the GoTo is what makes correct; when
                    // it finds no pane the shown module is whatever was there before, so the
                    // breakpoint is read from one module and set on another, and the reply names the
                    // line the caller asked for either way.
                    if (GoTo(module, breakLine, 1, project) is { } lost)
                    {
                        return HostError(lost);
                    }

                    // Read against the module the GoTo above has just made the shown one, in the
                    // workbook it belongs to. Keyed by name alone this read the TWIN's record when
                    // two workbooks shared the module name, so `state=on` saw a breakpoint that was
                    // not there and did nothing.
                    var alreadySet = _editorSurface?.Module is { } shownModule
                        && BreakpointsFor(shownModule).Contains(breakLine);

                    if (_editorSurface?.Module is { } queuedModule && _pendingUserBreakpointToggles.Count > 0)
                    {
                        var queuedCount = _pendingUserBreakpointToggles.Count(
                            entry => string.Equals(entry.Component, queuedModule, StringComparison.OrdinalIgnoreCase)
                                && string.Equals(entry.ProjectId, _shownProject, StringComparison.OrdinalIgnoreCase)
                                && entry.Line == breakLine
                        );

                        if ((queuedCount & 1) == 1)
                        {
                            alreadySet = !alreadySet;
                        }
                    }

                    // A STATE THIS DOES NOT KNOW IS REFUSED, not quietly taken as a toggle.
                    //
                    // Absent means toggle, which is the documented default and what the glyph margin
                    // sends. But `state=set` - a perfectly reasonable guess at the vocabulary, and one
                    // this author made - used to fall into that same default, so asking twice for a
                    // breakpoint to BE set left it clear, and nothing said the word had not been
                    // understood. That is the trap the analyzer's own host contract names for
                    // `moduleKind`: an unrecognised string that degrades silently is worse than one
                    // that fails, because the caller is told it worked.
                    if (wanted is { Length: > 0 } && wanted is not ("on" or "off"))
                    {
                        return HostError(
                            $"'{wanted}' is not a breakpoint state; pass on, off, " + "or leave it out to toggle"
                        );
                    }

                    var shouldSet = wanted switch
                    {
                        "on" => true,
                        "off" => false,
                        _ => !alreadySet
                    };

                    var toggleOutcome = BreakpointToggleOutcome.Applied;

                    if (shouldSet != alreadySet)
                    {
                        toggleOutcome = ToggleBreakpointOutcome(breakLine);
                    }

                    // The record as it stands NOW, not the state that was asked for. ToggleBreakpoint
                    // declines a line the editor will not carry one on - a blank line, a declaration -
                    // and the decline reaches the surface as a notice, so answering `wanted` here
                    // reported a breakpoint on lines that have never held one. When queued for the
                    // next poll tick (because another toggle was already posted on this tick), the
                    // toggle was accepted and will apply on the next tick.
                    var nowSet = toggleOutcome == BreakpointToggleOutcome.Queued
                        ? shouldSet
                        : (_editorSurface?.Module is { } afterModule
                            && BreakpointsFor(afterModule).Contains(breakLine));

                    return System.Text.Json.JsonSerializer.Serialize(
                        new DebugCommandReply(
                            nowSet,
                            VbeCommands.Command.ToggleBreakpoint,
                            nowSet == shouldSet
                                ? (nowSet ? "the breakpoint is set" : "the breakpoint is clear")
                                : $"the editor would not put a breakpoint on line {breakLine}"
                        ),
                        DebugJsonContext.Default.DebugCommandReply
                    );
                }

            case "module" when request.Query.TryGetValue("name", out var moduleName) && moduleName.Length > 0:
                {
                    request.Query.TryGetValue("project", out var projectDisplay);
                    var projectId = ResolveNamedProject(projectDisplay, out var moduleUnknown);

                    if (moduleUnknown is not null)
                    {
                        return HostError(moduleUnknown);
                    }

                    if (
                        request.Body.Length > 0
                        || string.Equals(request.Method, "POST", StringComparison.OrdinalIgnoreCase)
                    )
                    {
                        // A write goes through the session's own writer, so it carries everything
                        // a host rewrite carries: the baseline bookkeeping and the engine's
                        // live-copy correction (the stale-problems lesson). Passing clearUnwritten: true
                        // reconciles any stale unwritten buffer on the editor surface so a deferred
                        // flush cannot later overwrite this API write (#375).
                        var targetProjectId = ResolveModuleTargetProject(moduleName, projectId, out var writeAmbiguous);

                        if (writeAmbiguous is not null)
                        {
                            return HostError(writeAmbiguous);
                        }

                        var complaint = WriteModule(
                            moduleName,
                            request.Body,
                            out var writeOutcome,
                            targetProjectId,
                            hostRewrite: true,
                            clearUnwritten: true
                        );
                        return complaint is null
                            ? System.Text.Json.JsonSerializer.Serialize(
                                new DebugModuleWriteReply(
                                    true,
                                    0,
                                    string.Empty,
                                    moduleName,
                                    writeOutcome.ProjectDisplay,
                                    writeOutcome.ProjectId,
                                    writeOutcome.Round,
                                    writeOutcome.SyncedBuffer
                                ),
                                DebugJsonContext.Default.DebugModuleWriteReply
                            )
                            : HostError(complaint);
                    }

                    // live=1 reads the SURFACE's copy rather than the workbook's.
                    //
                    // They differ for as long as the developer has typed and the write-back timer has
                    // not fired, which is exactly the window every typing behaviour lives in: smart
                    // Enter, comment continuation and auto-indent all produce text that only exists in
                    // the editor until it is written. Without this there was no way to read what
                    // typing produced, so those features could only be checked by eye (2026-08-08).
                    if (Flag(request, "live"))
                    {
                        string? live;
                        string? liveProject = null;
                        var liveAmbiguous = false;

                        if (projectId is not null)
                        {
                            liveProject = DisplayFromProjectId(projectId);
                            live = _editorSurface?.TextOf(moduleName, liveProject);
                        }

                        else
                        {
                            var shownDisplay = DisplayFromProjectId(_shownProject);
                            live = shownDisplay is not null ? _editorSurface?.TextOf(moduleName, shownDisplay) : null;

                            if (live is not null)
                            {
                                liveProject = shownDisplay;
                            }

                            else if (_editorSurface is not null)
                            {
                                live = _editorSurface.TextOf(moduleName, null, out liveProject, out liveAmbiguous);
                            }
                        }

                        if (liveAmbiguous)
                        {
                            return HostError(
                                $"'{moduleName}' is open in multiple projects; pass project= to choose one."
                            );
                        }

                        var liveProjectId = projectId ?? ProjectIdFromDisplay(liveProject);
                        return live is null
                            ? HostError($"the surface holds no text for {moduleName}")
                            : System.Text.Json.JsonSerializer.Serialize(
                                new DebugModuleReply(moduleName, liveProject, live, liveProjectId),
                                DebugJsonContext.Default.DebugModuleReply
                            );
                    }

                    var readProjectId = ResolveModuleTargetProject(moduleName, projectId, out var readAmbiguous);

                    if (readAmbiguous is not null)
                    {
                        return HostError(readAmbiguous);
                    }

                    using var found = FindComponent(moduleName, readProjectId, out var foundProject);
                    var source = found is null ? null : ProjectReader.ReadSource(found);
                    return source is null
                        ? HostError($"no module named {moduleName}")
                        : System.Text.Json.JsonSerializer.Serialize(
                            new DebugModuleReply(moduleName, DisplayFromProjectId(foundProject), source, foundProject),
                            DebugJsonContext.Default.DebugModuleReply
                        );
                }

            case "caret" when request.Query.TryGetValue("line", out var caretLineText)
                && int.TryParse(caretLineText, out var caretLine)
                && caretLine >= 1:
                {
                    // Aiming, not scrolling. Every editor command acts on the caret - the host
                    // syncs it into the native pane first - so a Run or a Step meant for one
                    // procedure has to put the caret inside it, and revealLine cannot: pressing
                    // Run with the caret on line 1 opens the editor's Macros dialog and waits
                    // (2026-08-06). An optional module navigates there first.
                    var caretColumn = request.Query.TryGetValue("column", out var columnText)
                        && int.TryParse(columnText, out var parsedColumn)
                        ? parsedColumn
                        : 1;

                    if (request.Query.TryGetValue("module", out var caretModule) && caretModule.Length > 0)
                    {
                        // A navigation that finds no pane leaves the caret in the module already
                        // shown, and this route answered ok over it. The caller's next act is
                        // usually Run, Step or a breakpoint, all of which then land somewhere the
                        // caller did not ask for and believes they did not go.
                        request.Query.TryGetValue("project", out var caretProject);

                        if (GoTo(caretModule, caretLine, caretColumn, caretProject) is { } lost)
                        {
                            return HostError(lost);
                        }
                    }

                    _editorSurface?.SetCaret(caretLine, caretColumn);
                    return HostOk("the caret was set");
                }

            case "placement":
                RefreshSurfacePlacement();
                return HostOk();
        }

        return null;
    }

    private static Dictionary<string, string>? ParseKeybindingsQuery(string raw)
    {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);

        foreach (var pair in raw.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var eq = pair.IndexOf('=');

            if (eq <= 0)
            {
                continue;
            }

            var id = pair[..eq].Trim();
            var value = pair[(eq + 1)..].Trim();

            if (id.Length > 0)
            {
                map[id] = value;
            }
        }

        return map.Count > 0 ? map : null;
    }
}
