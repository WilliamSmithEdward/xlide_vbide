using System;
using System.IO;
using System.Text;
using System.Text.Json;
using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// A settings file is something a developer grows, never something they need: every value has
/// a shipping default, every broken file reads as the defaults, and every value round-trips.
/// </summary>
public class ProductSettingsTests
{
    [Fact]
    public void TheDefaultsAreTheCompanionEditors()
    {
        var settings = ProductSettings.Default;

        Assert.Equal("comfy", settings.BlockLayout);
        Assert.True(settings.ContinueCommentOnNewline);
        Assert.True(settings.MirrorCommentSpacing);
        Assert.Equal(4, settings.FormatIndentSize);

        // The grid, at six points, which is what the editor's own Options dialog ships.
        Assert.Equal("grid", settings.DesignerSnap);
        Assert.Equal(6, settings.DesignerGridSize);

        // The code at the size it was fixed at before it became a setting (#184, #201).
        Assert.Equal(100, settings.EditorZoom);
    }

    [Theory]
    [InlineData("objects", "objects")]
    [InlineData("OBJECTS", "objects")]
    [InlineData("off", "off")]
    [InlineData("grid", "grid")]
    [InlineData("whatever", "grid")]
    public void SnappingIsOneOfThreeAndAnythingElseIsTheGrid(string asked, string kept)
    {
        var settings = ProductSettings.Parse($"{{ \"designer.snap\": \"{asked}\" }}");

        Assert.Equal(kept, settings.DesignerSnap);
    }

    [Theory]
    [InlineData("light", "light")]
    [InlineData("DARK", "dark")]
    [InlineData("system", "system")]
    [InlineData("sepia", "system")]
    [InlineData("midnight", "midnight")]
    [InlineData("Royal-Blue", "royal-blue")]
    [InlineData("royal blue", "system")]
    [InlineData("high-contrast", "high-contrast")]
    [InlineData("High-Contrast-Light", "high-contrast-light")]
    [InlineData("high-contrast-dark", "high-contrast-dark")]
    [InlineData("high contrast", "system")]
    public void TheThemeIsOneItKnowsAndAnythingElseFollowsWindows(string asked, string kept)
    {
        var settings = ProductSettings.Parse($"{{ \"appearance.theme\": \"{asked}\" }}");

        Assert.Equal(kept, settings.Theme);
    }

    [Theory]
    [InlineData(0, 2)]
    [InlineData(1, 2)]
    [InlineData(-4, 2)]
    [InlineData(25, 24)]
    [InlineData(8, 8)]
    public void TheGridSizeIsClampedToItsLegalRange(int asked, int kept)
    {
        var settings = ProductSettings.Parse($"{{ \"designer.gridSize\": {asked} }}");

        Assert.Equal(kept, settings.DesignerGridSize);
    }

    /// <summary>
    /// A KEY THE FILE DOES NOT MENTION READS AS ITS SHIPPING DEFAULT, not as its type's zero.
    ///
    /// Every developer with a settings file written before a setting existed is in this case,
    /// which is every developer the day any setting is added. It went unnoticed for as long as
    /// every key in the record happened to be in every file: the grid arrived on 2026-08-16 and
    /// read back off as a two-point spacing - `default(bool)` and `default(int)` clamped - from
    /// a file that named neither.
    /// </summary>
    [Fact]
    public void AKeyTheFileNeverMentionsKeepsItsShippingDefault()
    {
        var settings = ProductSettings.Parse("{ \"format.indentSize\": 2 }");

        Assert.Equal(2, settings.FormatIndentSize);
        Assert.Equal("grid", settings.DesignerSnap);
        Assert.Equal(6, settings.DesignerGridSize);
        Assert.Equal("comfy", settings.BlockLayout);
        Assert.True(settings.ContinueCommentOnNewline);
        Assert.Equal("xlide", settings.SyncEngine);
        Assert.Equal("tree", settings.ExplorerView);
        Assert.Equal("system", settings.Theme);
        Assert.True(settings.HighlightOccurrences);
    }

    [Theory]
    [InlineData("folders", "folders")]
    [InlineData("FOLDERS", "folders")]
    [InlineData("type", "type")]
    [InlineData("TYPE", "type")]
    [InlineData("tree", "tree")]
    [InlineData("whatever", "tree")]
    public void TheExplorerViewIsOneOfThreeAndAnythingElseIsTheTree(string asked, string kept)
    {
        var settings = ProductSettings.Parse($"{{ \"explorer.view\": \"{asked}\" }}");

        Assert.Equal(kept, settings.ExplorerView);
        var roundTripped = ProductSettings.Parse(settings.ToJson());
        Assert.Equal(kept, roundTripped.ExplorerView);
    }

    [Theory]
    [InlineData("top", "top")]
    [InlineData("aboveUsage", "aboveUsage")]
    [InlineData("ABOVEUSAGE", "aboveUsage")]
    [InlineData("whatever", "top")]
    public void DeclareVariablePositionDefaultsToTopAndNormalizesAboveUsage(string asked, string kept)
    {
        Assert.Equal("top", ProductSettings.Default.DeclareVariablePosition);

        var settings = ProductSettings.Parse($"{{ \"editor.declareVariablePosition\": \"{asked}\" }}");

        Assert.Equal(kept, settings.DeclareVariablePosition);
        var roundTripped = ProductSettings.Parse(settings.ToJson());
        Assert.Equal(kept, roundTripped.DeclareVariablePosition);
    }

    /// <summary>
    /// A settings file written before the tabs option was removed still reads, and reads as
    /// spaces. The option could not be honoured: VBA's code store will not hold a tab, and
    /// expands any it is handed, so the page indented with tabs while the workbook held spaces.
    /// A developer who had it on gets the indent width they chose and nothing else changes.
    /// </summary>
    [Fact]
    public void AnOldFileAskingForTabsIsReadWithoutThem()
    {
        var settings = ProductSettings.Parse("{ \"format.useTabs\": true, \"format.indentSize\": 2 }");

        Assert.Equal(2, settings.FormatIndentSize);
    }

    /// <summary>
    /// A settings file written before the canonical-keywords option was removed still reads.
    ///
    /// The same shape as the tabs option above, and removed for the same kind of reason: the
    /// switch could not be honoured. Two paths canonicalise keywords before the formatter is ever
    /// asked and neither consulted it, so a developer who turned it off watched their keywords be
    /// respelled anyway. Formatting still respells, always; the promise is what went.
    /// </summary>
    [Fact]
    public void AnOldFileAskingForPlainKeywordsIsReadWithoutThem()
    {
        var settings = ProductSettings.Parse("{ \"format.canonicalKeywords\": false, \"format.indentSize\": 3 }");

        Assert.Equal(3, settings.FormatIndentSize);
    }

    [Theory]
    [InlineData(0, 1)]
    [InlineData(-3, 1)]
    [InlineData(9, 8)]
    [InlineData(100, 8)]
    [InlineData(2, 2)]
    public void TheIndentSizeIsClampedToItsLegalRange(int asked, int kept)
    {
        var settings = ProductSettings.Parse($"{{ \"format.indentSize\": {asked} }}");

        Assert.Equal(kept, settings.FormatIndentSize);
    }

    /// <summary>
    /// Zero and below are a file with nothing usable in the key, which reads as the default
    /// rather than as the smallest size: nobody asks for invisible text.
    /// </summary>
    [Theory]
    [InlineData(0, 100)]
    [InlineData(-4, 100)]
    [InlineData(3, 50)]
    [InlineData(50, 50)]
    [InlineData(110, 110)]
    [InlineData(300, 300)]
    [InlineData(4000, 300)]
    public void TheEditorZoomIsClampedToItsLegalRange(int asked, int kept)
    {
        var settings = ProductSettings.Parse($"{{ \"editor.zoom\": {asked} }}");

        Assert.Equal(kept, settings.EditorZoom);
    }

    /// <summary>
    /// The interface text size is held to its range, and nothing usable reads as the default.
    /// The scale the pages are zoomed by is the size over the default one, so 12 leaves them
    /// exactly as they were before there was a setting (#202).
    /// </summary>
    [Theory]
    [InlineData(0, 12, 1.0)]
    [InlineData(-3, 12, 1.0)]
    [InlineData(4, 9, 0.75)]
    [InlineData(12, 12, 1.0)]
    [InlineData(15, 15, 1.25)]
    [InlineData(18, 18, 1.5)]
    [InlineData(200, 20, 20.0 / 12.0)]
    public void TheInterfaceTextSizeIsClampedAndScalesFromTwelve(int asked, int kept, double scale)
    {
        var settings = ProductSettings.Parse($"{{ \"ui.fontSize\": {asked} }}");

        Assert.Equal(kept, settings.UiFontSize);
        Assert.Equal(scale, settings.UiScale, 6);
    }

    [Fact]
    public void TheInterfaceTextSizeRoundTripsAndItsScaleIsNotWritten()
    {
        var written = (ProductSettings.Default with { UiFontSize = 15 }).ToJson();

        Assert.Equal(15, ProductSettings.Parse(written).UiFontSize);
        Assert.DoesNotContain("UiScale", written, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(0, 0)]
    [InlineData(-4, 0)]
    [InlineData(4, 9)]
    [InlineData(9, 9)]
    [InlineData(16, 16)]
    [InlineData(24, 24)]
    [InlineData(99, 24)]
    public void TheToolPaneTextSizeDefaultsToZeroAndClampsPositiveValues(int asked, int kept)
    {
        var settings = ProductSettings.Parse($"{{ \"ui.toolPaneFontSize\": {asked} }}");

        Assert.Equal(kept, settings.ToolPaneFontSize);
    }

    [Fact]
    public void TheToolPaneTextSizeRoundTrips()
    {
        var written = (ProductSettings.Default with { ToolPaneFontSize = 16 }).ToJson();

        Assert.Equal(16, ProductSettings.Parse(written).ToolPaneFontSize);
    }

    [Theory]
    [InlineData("{}", "pinToBottom", true)]
    [InlineData("{ \"explorer.pinPersonalToBottom\": false }", "noChange", false)]
    [InlineData("{ \"explorer.personalWorkbookMode\": \"noChange\" }", "noChange", false)]
    [InlineData("{ \"explorer.personalWorkbookMode\": \"pinToBottom\" }", "pinToBottom", true)]
    [InlineData("{ \"explorer.personalWorkbookMode\": \"hidden\" }", "hidden", false)]
    [InlineData("{ \"explorer.personalWorkbookMode\": \"HIDDEN\" }", "hidden", false)]
    public void PersonalWorkbookModeNormalizesAndMigratesLegacyFlag(
        string json,
        string expectedMode,
        bool expectedLegacyPin
    )
    {
        var settings = ProductSettings.Parse(json);

        Assert.Equal(expectedMode, settings.ExplorerPersonalWorkbookMode);
        Assert.Equal(expectedLegacyPin, settings.ExplorerPinPersonalToBottom);
    }

    [Fact]
    public void TheEditorZoomRoundTrips()
    {
        var written = (ProductSettings.Default with { EditorZoom = 150 }).ToJson();

        Assert.Equal(150, ProductSettings.Parse(written).EditorZoom);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("not json at all")]
    [InlineData("{ \"editor.blockLayout\": 17 }")]
    public void AnythingUnreadableReadsAsTheDefaults(string? json) =>
        Assert.Equal(ProductSettings.Default, ProductSettings.Parse(json));

    [Fact]
    public void ValuesRoundTripThroughTheFileText()
    {
        var settings = new ProductSettings
        {
            BlockLayout = "compact",
            ContinueCommentOnNewline = false,
            MirrorCommentSpacing = false
        };

        Assert.Equal(settings, ProductSettings.Parse(settings.ToJson()));
    }

    [Fact]
    public void AnUnknownLayoutNormalisesToComfy()
    {
        var settings = ProductSettings.Parse("{ \"editor.blockLayout\": \"sideways\" }");

        Assert.Equal("comfy", settings.BlockLayout);
    }

    [Fact]
    public void UnknownKeysAreToleratedAndKnownOnesStillRead()
    {
        var settings = ProductSettings.Parse(
            "{ \"someday.newSetting\": true, \"editor.continueCommentOnNewline\": false }"
        );

        Assert.False(settings.ContinueCommentOnNewline);
        Assert.Equal("comfy", settings.BlockLayout);
    }

    [Fact]
    public void IgnoredProjectsRoundTripNormalizedAndDeduplicated()
    {
        var settings = new ProductSettings
        {
            IgnoredProjects = [
                "  C:/Program Files/Microsoft Office/Library/Analysis/FUNCRES.XLAM  ",
                "c:\\program files\\microsoft office\\library\\analysis\\funcres.xlam", "", "   ", "Book2.xlsm"
            ]
        };

        var roundTripped = ProductSettings.Parse(settings.ToJson());

        Assert.NotNull(roundTripped.IgnoredProjects);
        Assert.Equal(
            ["Book2.xlsm", "C:\\Program Files\\Microsoft Office\\Library\\Analysis\\FUNCRES.XLAM"],
            roundTripped.IgnoredProjects
        );
    }

    [Fact]
    public void IsProjectIgnoredMatchesFullPathFileNameDisplayNameAndProjectName()
    {
        var settings = new ProductSettings
        {
            IgnoredProjects = [@"C:\AddIns\CustomTools.xlam", "FUNCRES.XLAM", "UnsavedBook"]
        }.Normalized();

        Assert.True(settings.IsProjectIgnored(@"c:\addins\customtools.xlam", "CustomTools.xlam", "CustomTools"));
        Assert.True(settings.IsProjectIgnored(@"C:/Program Files/Office/FUNCRES.XLAM", "FUNCRES.XLAM", "funcres"));
        Assert.True(settings.IsProjectIgnored("unsaved-1", "UnsavedBook", "VBAProject"));
        Assert.False(settings.IsProjectIgnored(@"C:\Work\MyWorkbook.xlsm", "MyWorkbook.xlsm", "VBAProject"));
        Assert.False(settings.IsProjectIgnored(@"C:\Other\CustomTools.xlam", "CustomTools.xlam", "CustomTools"));
    }

    [Fact]
    public void IsProjectIgnoredDoesNotWildcardMatchGenericDefaultProjectNames()
    {
        var settings = new ProductSettings { IgnoredProjects = ["VBAProject", "Project", "MyCustomLib"] }.Normalized();

        // Generic default VBA project names must not wildcard-ignore unrelated workbooks or databases (#567).
        Assert.False(settings.IsProjectIgnored(@"C:\Work\Budget.xlsm", "Budget.xlsm", "VBAProject"));
        Assert.False(settings.IsProjectIgnored("vbaproject#1234", "Book1", "VBAProject"));
        Assert.False(settings.IsProjectIgnored(@"C:\Work\Orders.accdb", "Orders.accdb", "Project"));

        // Explicit display name match and custom non-default project names still match.
        Assert.True(settings.IsProjectIgnored("vbaproject#9999", "VBAProject", "VBAProject"));
        Assert.True(settings.IsProjectIgnored(@"C:\Work\Helper.xlam", "Helper.xlam", "MyCustomLib"));
    }

    [Theory]
    [InlineData("", "", "en")]
    [InlineData("   ", "", "en")]
    [InlineData("en", "en", "en")]
    [InlineData("JA", "ja", "ja")]
    [InlineData("ja-JP", "ja", "ja")]
    [InlineData("zh", "zh-cn", "zh-cn")]
    [InlineData("zh-SG", "zh-cn", "zh-cn")]
    [InlineData("zh-CN", "zh-cn", "zh-cn")]
    [InlineData("zh_Hans_CN", "zh-cn", "zh-cn")]
    [InlineData("zh-TW", "zh-tw", "zh-tw")]
    [InlineData("zh-HK", "zh-tw", "zh-tw")]
    [InlineData("zh-Hant-HK", "zh-tw", "zh-tw")]
    [InlineData("ar-EG", "arz", "arz")]
    [InlineData("arz-EG", "arz", "arz")]
    [InlineData("ar-SA", "ar", "ar")]
    [InlineData("pcm-NG", "pcm", "pcm")]
    [InlineData("pt-PT", "pt-br", "pt-br")]
    [InlineData("iw-IL", "he", "he")]
    [InlineData("in-ID", "id", "id")]
    [InlineData("tlh-KL", "", "en")]
    public void LanguageNormalizesRegionalTagsAndPreservesUnsetDefault(
        string raw,
        string expectedStored,
        string expectedEffective
    )
    {
        var settings = ProductSettings.Parse($"{{ \"language\": \"{raw}\" }}");

        Assert.Equal(expectedStored, settings.Language);
        Assert.Equal(expectedEffective, settings.EffectiveLanguage);
        Assert.False(settings.LanguageWelcomeDismissed);
    }

    [Fact]
    public void SupportedLanguagesContainsAllTwentyFourPacksInEnglishAlphabeticalOrder()
    {
        Assert.Equal("", ProductSettings.Default.Language);
        Assert.Equal("en", ProductSettings.Default.EffectiveLanguage);
        Assert.False(ProductSettings.Default.LanguageWelcomeDismissed);

        var nullLanguage = ProductSettings.Parse("{ \"language\": null }");
        Assert.Equal("", nullLanguage.Language);
        Assert.Equal("en", nullLanguage.EffectiveLanguage);

        string[] expectedOrder = [
            "bn", "arz", "en", "fr", "de", "ha", "he", "hi", "id", "it", "ja", "ko", "zh-cn", "zh-tw", "mr", "pcm",
            "pt-br", "ru", "es", "ar", "sw", "te", "ur", "vi"
        ];

        Assert.Equal(expectedOrder, ProductSettings.SupportedLanguages);

        foreach (var code in ProductSettings.SupportedLanguages)
        {
            var json = new ProductSettings
            {
                Language = code,
                LanguageWelcomeDismissed = true
            }.ToJson();
            Assert.DoesNotContain("EffectiveLanguage", json, StringComparison.OrdinalIgnoreCase);

            var roundTripped = ProductSettings.Parse(json);
            Assert.Equal(code, roundTripped.Language);
            Assert.Equal(code, roundTripped.EffectiveLanguage);
            Assert.True(roundTripped.LanguageWelcomeDismissed);
        }
    }

    [Fact]
    public void EditorFontFamilyRoundTripsAndSanitizesCssDelimiters()
    {
        Assert.Equal(string.Empty, ProductSettings.Default.EditorFontFamily);

        var jp = new ProductSettings { EditorFontFamily = "  BIZ UDゴシック  " };
        var roundTripped = ProductSettings.Parse(jp.ToJson());
        Assert.Equal("BIZ UDゴシック", roundTripped.EditorFontFamily);

        Assert.Equal("JetBrains Mono", ProductSettings.NormalizeFontFamily("  \"JetBrains Mono\";{}\r\n  "));
        Assert.Equal(string.Empty, ProductSettings.NormalizeFontFamily("   \"';{}\r\n\t  "));
        Assert.Equal(
            ProductSettings.MaximumFontFamilyLength,
            ProductSettings.NormalizeFontFamily(new string('A', 200)).Length
        );
    }

    [Fact]
    public void ToolbarPinnedCommandsAndEditorKeybindingsRoundTripAndNormalize()
    {
        Assert.Null(ProductSettings.Default.ToolbarPinnedCommands);
        Assert.Null(ProductSettings.Default.EditorKeybindings);

        var settings = new ProductSettings
        {
            ToolbarPinnedCommands = [
                "  editor.action.addCommentLine  ", "editor.action.removeCommentLine", "editor.action.addCommentLine",
                "", "bad id with spaces", "save"
            ],
            EditorKeybindings = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["editor.action.addCommentLine"] = "  Ctrl+Alt+C\r\n ",
                ["save"] = "",
                [" bad key "] = "Ctrl+K",
                ["compile"] = "Ctrl+Shift+B"
            }
        };

        var roundTripped = ProductSettings.Parse(settings.ToJson());

        Assert.Equal(
            ["editor.action.addCommentLine", "editor.action.removeCommentLine", "save"],
            roundTripped.ToolbarPinnedCommands
        );
        Assert.NotNull(roundTripped.EditorKeybindings);
        Assert.Equal(3, roundTripped.EditorKeybindings!.Count);
        Assert.Equal("Ctrl+Shift+B", roundTripped.EditorKeybindings["compile"]);
        Assert.Equal("Ctrl+Alt+C", roundTripped.EditorKeybindings["editor.action.addCommentLine"]);
        Assert.Equal(string.Empty, roundTripped.EditorKeybindings["save"]);
    }

    [Theory]
    [InlineData("solid", "solid")]
    [InlineData("dashed", "dashed")]
    [InlineData("DASHED", "dashed")]
    [InlineData("dotted", "dotted")]
    [InlineData("off", "off")]
    [InlineData("bogus", "solid")]
    [InlineData("", "solid")]
    public void IndentGuideStyleRoundTripsAndNormalizes(string input, string expected)
    {
        var roundTripped = ProductSettings.Parse(new ProductSettings { IndentGuideStyle = input }.ToJson());
        Assert.Equal(expected, roundTripped.IndentGuideStyle);
    }

    [Fact]
    public void HiddenPaneBadgesRoundTripAndNormalize()
    {
        Assert.Null(ProductSettings.Default.HiddenPaneBadges);

        var settings = new ProductSettings
        {
            HiddenPaneBadges = [" Regions ", "bookmarks", "REGIONS", "", "bad pane!", "callstack"]
        };
        var roundTripped = ProductSettings.Parse(settings.ToJson());

        Assert.Equal(["bookmarks", "callstack", "regions"], roundTripped.HiddenPaneBadges);

        var emptyRoundTripped = ProductSettings.Parse(new ProductSettings { HiddenPaneBadges = [] }.ToJson());
        Assert.Null(emptyRoundTripped.HiddenPaneBadges);
    }

    [Theory]
    [InlineData("keepOpen", "keepOpen")]
    [InlineData("KEEPOPEN", "keepOpen")]
    [InlineData("onEditorFollow", "onEditorFollow")]
    [InlineData("ONEDITORFOLLOW", "onEditorFollow")]
    [InlineData("always", "always")]
    [InlineData("ALWAYS", "always")]
    [InlineData("bogus", "keepOpen")]
    [InlineData("", "keepOpen")]
    public void ExplorerFolderAutoCollapseRoundTripsAndNormalizes(string input, string expected)
    {
        Assert.Equal("keepOpen", ProductSettings.Default.ExplorerFolderAutoCollapse);
        var roundTripped = ProductSettings.Parse(new ProductSettings { ExplorerFolderAutoCollapse = input }.ToJson());
        Assert.Equal(expected, roundTripped.ExplorerFolderAutoCollapse);
    }

    [Theory]
    [InlineData("always", "always")]
    [InlineData("ALWAYS", "always")]
    [InlineData("onEditorFollow", "onEditorFollow")]
    [InlineData("ONEDITORFOLLOW", "onEditorFollow")]
    [InlineData("keepOpen", "keepOpen")]
    [InlineData("KEEPOPEN", "keepOpen")]
    [InlineData("bogus", "always")]
    [InlineData("", "always")]
    public void ExplorerModuleAutoCollapseRoundTripsAndNormalizes(string input, string expected)
    {
        Assert.Equal("always", ProductSettings.Default.ExplorerModuleAutoCollapse);
        var roundTripped = ProductSettings.Parse(new ProductSettings { ExplorerModuleAutoCollapse = input }.ToJson());
        Assert.Equal(expected, roundTripped.ExplorerModuleAutoCollapse);
    }

    [Theory]
    [InlineData("wordStart", "wordStart")]
    [InlineData("WORDSTART", "wordStart")]
    [InlineData("vbe", "wordStart")]
    [InlineData("windows", "wordStart")]
    [InlineData("wordEnd", "wordEnd")]
    [InlineData("WORDEND", "wordEnd")]
    [InlineData("vscode", "wordEnd")]
    [InlineData("bogus", "wordStart")]
    [InlineData("", "wordStart")]
    public void WordNavigationRoundTripsAndNormalizes(string input, string expected)
    {
        Assert.Equal("wordStart", ProductSettings.Default.WordNavigation);
        var roundTripped = ProductSettings.Parse(new ProductSettings { WordNavigation = input }.ToJson());
        Assert.Equal(expected, roundTripped.WordNavigation);
    }

    [Theory]
    [InlineData("always", "always")]
    [InlineData("ALWAYS", "always")]
    [InlineData("on", "always")]
    [InlineData("breakOnly", "breakOnly")]
    [InlineData("BREAKONLY", "breakOnly")]
    [InlineData("break", "breakOnly")]
    [InlineData("break-only", "breakOnly")]
    [InlineData("vbe", "breakOnly")]
    [InlineData("never", "never")]
    [InlineData("NEVER", "never")]
    [InlineData("off", "never")]
    [InlineData("manual", "never")]
    [InlineData("bogus", "always")]
    [InlineData("", "always")]
    public void HoverPopupRoundTripsAndNormalizes(string input, string expected)
    {
        Assert.Equal("always", ProductSettings.Default.HoverPopup);
        var roundTripped = ProductSettings.Parse(new ProductSettings { HoverPopup = input }.ToJson());
        Assert.Equal(expected, roundTripped.HoverPopup);
    }

    [Theory]
    [InlineData("current", "current")]
    [InlineData("CURRENT", "current")]
    [InlineData("fullChain", "fullChain")]
    [InlineData("FULLCHAIN", "fullChain")]
    [InlineData("bogus", "current")]
    [InlineData("", "current")]
    public void CallStackModeRoundTripsAndNormalizes(string input, string expected)
    {
        Assert.Equal("current", ProductSettings.Default.CallStackMode);
        var roundTripped = ProductSettings.Parse(new ProductSettings { CallStackMode = input }.ToJson());
        Assert.Equal(expected, roundTripped.CallStackMode);
    }

    [Fact]
    public void CodeStyleDefaultsToNullAndRoundTripsRulesCustomPresetsAndAutoStyle()
    {
        Assert.Null(ProductSettings.Default.CodeStyle);

        var rawJson = """
        {
          "format.indentSize": 4,
          "codeStyle": {
            "enabled": true,
            "preset": "custom:team-vba",
            "indentWidth": 2,
            "indentStyle": "space",
            "tabWidth": 4,
            "lineEnding": "CRLF",
            "hosts": ["Excel", "WORD", "bogus", "excel"],
            "rules": {
              "align-declarations": {
                "enabled": true,
                "options": {
                  "style": "column",
                  "max-column": 60,
                  "ignore": ["Foo", "Bar"]
                }
              },
              "bad rule!": {
                "enabled": true
              }
            },
            "autoStyle": {
              "formatOnSave": true,
              "onLineCommit": true,
              "onQuickFix": true,
              "lineCommitRules": ["Spacing", "align-declarations", "spacing", "bad!"]
            },
            "customPresets": {
              "team-vba": {
                "name": "  Team VBA  ",
                "base": "AUTHOR",
                "indentWidth": 2,
                "indentStyle": "space",
                "tabWidth": 4,
                "lineEnding": "crlf",
                "hosts": ["excel", "word"],
                "rules": {
                  "comment-space": { "enabled": true }
                },
                "autoStyle": {
                  "formatOnSave": true,
                  "onLineCommit": true,
                  "onQuickFix": false,
                  "lineCommitRules": ["spacing"]
                }
              },
              "invalid slug!": {
                "name": "Ignored"
              }
            }
          }
        }
        """;

        var parsed = ProductSettings.Parse(rawJson);
        Assert.NotNull(parsed.CodeStyle);
        var cs = parsed.CodeStyle!;
        Assert.True(cs.Enabled);
        Assert.Equal("custom:team-vba", cs.Preset);
        Assert.Equal(2, cs.IndentWidth);
        Assert.Equal("space", cs.IndentStyle);
        Assert.Equal(4, cs.TabWidth);
        Assert.Equal("crlf", cs.LineEnding);
        Assert.Equal(["excel", "word"], cs.Hosts);
        Assert.NotNull(cs.Rules);
        Assert.Single(cs.Rules!);
        Assert.True(cs.Rules!["align-declarations"].Enabled);
        Assert.Equal("column", cs.Rules["align-declarations"].Options!["style"].GetString());
        Assert.Equal(60, cs.Rules["align-declarations"].Options!["max-column"].GetInt32());
        Assert.NotNull(cs.AutoStyle);
        Assert.True(cs.AutoStyle!.FormatOnSave);
        Assert.True(cs.AutoStyle.OnLineCommit);
        Assert.True(cs.AutoStyle.OnQuickFix);
        Assert.Equal(["align-declarations", "spacing"], cs.AutoStyle.LineCommitRules);
        Assert.NotNull(cs.CustomPresets);
        Assert.Single(cs.CustomPresets!);
        Assert.Equal("Team VBA", cs.CustomPresets!["team-vba"].Name);
        Assert.Equal("full", cs.CustomPresets["team-vba"].Base);

        var roundTripped = ProductSettings.Parse(parsed.ToJson());
        Assert.NotNull(roundTripped.CodeStyle);
        Assert.True(roundTripped.CodeStyle!.Enabled);
        Assert.Equal("custom:team-vba", roundTripped.CodeStyle.Preset);
        Assert.Equal(2, roundTripped.CodeStyle.IndentWidth);
        Assert.Equal("column", roundTripped.CodeStyle.Rules!["align-declarations"].Options!["style"].GetString());
        Assert.Equal(["align-declarations", "spacing"], roundTripped.CodeStyle.AutoStyle!.LineCommitRules);
        Assert.Equal("Team VBA", roundTripped.CodeStyle.CustomPresets!["team-vba"].Name);
    }

    [Fact]
    public void CodeStyleClampsNumericBoundsAndMigratesRemovedPresetNames()
    {
        var rawJson = """
        {
          "codeStyle": {
            "preset": "unknown-preset",
            "indentWidth": 99,
            "indentStyle": "weird",
            "tabWidth": 0,
            "lineEnding": "cr",
            "hosts": []
          }
        }
        """;

        var parsed = ProductSettings.Parse(rawJson);
        Assert.NotNull(parsed.CodeStyle);
        Assert.True(parsed.CodeStyle!.Enabled);
        Assert.Equal("default", parsed.CodeStyle.Preset);
        Assert.Equal(16, parsed.CodeStyle.IndentWidth);
        Assert.Equal("space", parsed.CodeStyle.IndentStyle);
        Assert.Equal(16, parsed.CodeStyle.TabWidth);
        Assert.Equal("auto", parsed.CodeStyle.LineEnding);
        Assert.Empty(parsed.CodeStyle.Hosts!);
        Assert.NotNull(parsed.CodeStyle.AutoStyle);
        Assert.False(parsed.CodeStyle.AutoStyle!.FormatOnSave);
        Assert.True(parsed.CodeStyle.AutoStyle.OnLineCommit);

        // Legacy "none" preset normalizes to "default" with master Enabled = false.
        var legacyNone = ProductSettings.Parse("{ \"codeStyle\": { \"preset\": \"none\" } }");
        Assert.NotNull(legacyNone.CodeStyle);
        Assert.Equal("default", legacyNone.CodeStyle!.Preset);
        Assert.False(legacyNone.CodeStyle.Enabled);

        // Legacy "xlide" preset normalizes to "default" with master Enabled = true.
        var legacyXlide = ProductSettings.Parse("{ \"codeStyle\": { \"preset\": \"xlide\" } }");
        Assert.NotNull(legacyXlide.CodeStyle);
        Assert.Equal("default", legacyXlide.CodeStyle!.Preset);
        Assert.True(legacyXlide.CodeStyle.Enabled);

        // Legacy "author" preset normalizes to "full" with crlf + all 4 host defaults.
        var legacyAuthor = ProductSettings.Parse("{ \"codeStyle\": { \"preset\": \"author\" } }");
        Assert.NotNull(legacyAuthor.CodeStyle);
        Assert.Equal("full", legacyAuthor.CodeStyle!.Preset);
        Assert.True(legacyAuthor.CodeStyle.Enabled);
        Assert.Equal("crlf", legacyAuthor.CodeStyle.LineEnding);
        Assert.Equal(["excel", "word", "powerpoint", "access"], legacyAuthor.CodeStyle.Hosts);

        // Native "full" preset preserves crlf + all 4 host defaults.
        var nativeFull = ProductSettings.Parse("{ \"codeStyle\": { \"preset\": \"full\" } }");
        Assert.NotNull(nativeFull.CodeStyle);
        Assert.Equal("full", nativeFull.CodeStyle!.Preset);
        Assert.Equal("crlf", nativeFull.CodeStyle.LineEnding);
        Assert.Equal(["excel", "word", "powerpoint", "access"], nativeFull.CodeStyle.Hosts);
    }

    [Fact]
    public void CodeStyleLegacyMigrationPreservesIndentAndAutoAlignBidirectionally()
    {
        var migrated = ProductSettings.CreateMigratedCodeStyle(2, autoAlignAsKeywords: true);
        Assert.Equal(2, migrated.IndentWidth);
        Assert.Equal(2, migrated.TabWidth);
        Assert.NotNull(migrated.Rules);
        Assert.True(migrated.Rules!["align-declarations"].Enabled);
        Assert.Equal("column", migrated.Rules["align-declarations"].Options!["style"].GetString());
        Assert.NotNull(migrated.AutoStyle);
        Assert.True(migrated.AutoStyle!.OnQuickFix);
        Assert.Equal(
            ["align-declarations", "identifier-case", "keyword-case", "spacing", "trailing-whitespace"],
            migrated.AutoStyle.LineCommitRules
        );
        Assert.True(ProductSettings.IsLegacyAutoAlignActive(migrated));

        var disabled = ProductSettings.ApplyLegacyAutoAlign(migrated, 2, autoAlignAsKeywords: false);
        Assert.False(disabled.Rules!["align-declarations"].Enabled);
        Assert.False(disabled.AutoStyle!.OnQuickFix);
        Assert.Equal(ProductSettings.DefaultCodeStyleLineCommitRules, disabled.AutoStyle.LineCommitRules);
        Assert.False(ProductSettings.IsLegacyAutoAlignActive(disabled));

        // Explicit v2 empty lineCommitRules stays empty (never silently repopulated with defaults).
        var explicitEmpty = ProductSettings.Parse(
            """{ "codeStyle": { "schemaVersion": 2, "preset": "default", "autoStyle": { "onLineCommit": false, "lineCommitRules": [] } } }"""
        );
        Assert.NotNull(explicitEmpty.CodeStyle?.AutoStyle);
        Assert.Equal(2, explicitEmpty.CodeStyle!.SchemaVersion);
        Assert.False(explicitEmpty.CodeStyle.AutoStyle!.OnLineCommit);
        Assert.Empty(explicitEmpty.CodeStyle.AutoStyle.LineCommitRules!);

        // Omitted autoStyle / omitted lineCommitRules defaults to the 4 vanilla VBE rules.
        var omittedAuto = ProductSettings.Parse("""{ "codeStyle": { "preset": "default" } }""");
        Assert.True(omittedAuto.CodeStyle!.AutoStyle!.OnLineCommit);
        Assert.Equal(ProductSettings.DefaultCodeStyleLineCommitRules, omittedAuto.CodeStyle.AutoStyle.LineCommitRules);
    }

    [Fact]
    public void CodeStyleV1ToV2MigrationUpgradesDefaultOnceAndPreservesLaterOptOutAcrossColdRestart()
    {
        // v1 Default preset persisted onLineCommit=true, lineCommitRules=[] (or false/[]) with no schemaVersion.
        var v1DefaultJson = """
        {
          "appearance.theme": "light",
          "codeStyle": {
            "enabled": true,
            "preset": "default",
            "autoStyle": {
              "formatOnSave": false,
              "onLineCommit": true,
              "onQuickFix": false,
              "lineCommitRules": []
            }
          }
        }
        """;
        var migrated = ProductSettings.Parse(v1DefaultJson);
        Assert.NotNull(migrated.CodeStyle);
        Assert.Equal(ProductSettings.CurrentCodeStyleSchemaVersion, migrated.CodeStyle!.SchemaVersion);
        Assert.True(migrated.CodeStyle.AutoStyle!.OnLineCommit);
        Assert.Equal(ProductSettings.DefaultCodeStyleLineCommitRules, migrated.CodeStyle.AutoStyle.LineCommitRules);

        // v1 Default with legacy align-declarations unions cleanly with the 4 defaults.
        var v1Align = ProductSettings.Parse(
            """{ "codeStyle": { "preset": "default", "autoStyle": { "onLineCommit": true, "onQuickFix": true, "lineCommitRules": ["align-declarations"] } } }"""
        );
        Assert.Equal(
            ["align-declarations", "identifier-case", "keyword-case", "spacing", "trailing-whitespace"],
            v1Align.CodeStyle!.AutoStyle!.LineCommitRules
        );

        // v1 legacy formatOnSave=true without saveRules materializes all 25 fixable rules.
        var v1Save = ProductSettings.Parse(
            """{ "codeStyle": { "preset": "default", "autoStyle": { "formatOnSave": true, "onLineCommit": true, "lineCommitRules": [] } } }"""
        );
        Assert.True(v1Save.CodeStyle!.AutoStyle!.FormatOnSave);
        Assert.Equal(ProductSettings.AllFixableCodeStyleRules, v1Save.CodeStyle.AutoStyle.SaveRules);

        // v1 Full/Minimal/disabled presets keep their explicit empty Enter rules untouched.
        var v1Minimal = ProductSettings.Parse(
            """{ "codeStyle": { "preset": "minimal", "autoStyle": { "onLineCommit": false, "lineCommitRules": [] } } }"""
        );
        Assert.Equal(2, v1Minimal.CodeStyle!.SchemaVersion);
        Assert.False(v1Minimal.CodeStyle.AutoStyle!.OnLineCommit);
        Assert.Empty(v1Minimal.CodeStyle.AutoStyle.LineCommitRules!);

        // End-to-end UserStateStore persistence: Process 1 loads v1 settings.json, persists schemaVersion=2,
        // user opts out of Enter rules, Process 2 cold-restarts and preserves the explicit opt-out.
        var tempRoot = Path.Combine(
            Path.GetTempPath(),
            "xlide-v1-v2-mig-"
                + Guid
                    .NewGuid()
                    .ToString("N")
        );

        try
        {
            Directory.CreateDirectory(tempRoot);
            var store = new UserStateStore(tempRoot);
            var settingsPath = store.PathFor(UserStateStore.SettingsFile);
            Directory.CreateDirectory(Path.GetDirectoryName(settingsPath)!);
            File.WriteAllText(settingsPath, v1DefaultJson, new UTF8Encoding(false));

            var raw1 = store.Read(UserStateStore.SettingsFile);
            var loaded1 = ProductSettings.Parse(raw1);
            Assert.True(ProductSettings.TryBuildPreMigrationBaseline(raw1, loaded1, out var baseline));
            var merged1 = store.ApplyChanges(UserStateStore.SettingsFile, baseline, loaded1.ToJson());
            var saved1 = ProductSettings.Parse(merged1);
            Assert.Equal("light", saved1.Theme);
            Assert.Equal(2, saved1.CodeStyle!.SchemaVersion);
            Assert.Equal(ProductSettings.DefaultCodeStyleLineCommitRules, saved1.CodeStyle.AutoStyle!.LineCommitRules);

            // Second load on already-migrated disk file requires no migration write.
            var rawAfterMig = store.Read(UserStateStore.SettingsFile);
            Assert.False(ProductSettings.TryBuildPreMigrationBaseline(rawAfterMig, saved1, out _));

            // User explicitly opts out of all On Enter rules and enables per-rule Save + Problems.
            var optedOut = saved1 with
            {
                CodeStyle = saved1.CodeStyle with
                {
                    AutoStyle = saved1.CodeStyle.AutoStyle with
                    {
                        FormatOnSave = true,
                        SaveRules = ["spacing"],
                        OnLineCommit = false,
                        LineCommitRules = [],
                        ProblemRules = ["max-line-length", "spacing"]
                    }
                }
            };
            store.ApplyChanges(UserStateStore.SettingsFile, saved1.ToJson(), optedOut.ToJson());

            // Cold restart (Process 2): explicit opt-out and per-rule Save/Problems persist intact.
            var coldRestart = ProductSettings.Parse(store.Read(UserStateStore.SettingsFile));
            Assert.Equal("light", coldRestart.Theme);
            Assert.Equal(2, coldRestart.CodeStyle!.SchemaVersion);
            Assert.False(coldRestart.CodeStyle.AutoStyle!.OnLineCommit);
            Assert.Empty(coldRestart.CodeStyle.AutoStyle.LineCommitRules!);
            Assert.True(coldRestart.CodeStyle.AutoStyle.FormatOnSave);
            Assert.Equal(["spacing"], coldRestart.CodeStyle.AutoStyle.SaveRules);
            Assert.Equal(["max-line-length", "spacing"], coldRestart.CodeStyle.AutoStyle.ProblemRules);
        }

        finally
        {
            if (Directory.Exists(tempRoot))
            {
                Directory.Delete(tempRoot, recursive: true);
            }
        }
    }

    [Fact]
    public void CodeStyleDeriveRuleSyncedSettingsMatchesPresetAndOverrides()
    {
        var defaultSynced = ProductSettings.DeriveRuleSyncedSettings(new CodeStyleSettings { Preset = "default" });
        Assert.True(defaultSynced.InsertOptionExplicit);
        Assert.Equal("top", defaultSynced.DeclareVariablePosition);
        Assert.False(defaultSynced.SmartEnterOmitNextVariable);

        var fullSynced = ProductSettings.DeriveRuleSyncedSettings(new CodeStyleSettings { Preset = "full" });
        Assert.True(fullSynced.InsertOptionExplicit);
        Assert.Equal("top", fullSynced.DeclareVariablePosition);
        Assert.True(fullSynced.SmartEnterOmitNextVariable);

        var minimalSynced = ProductSettings.DeriveRuleSyncedSettings(new CodeStyleSettings { Preset = "minimal" });
        Assert.False(minimalSynced.InsertOptionExplicit);
        Assert.Equal("top", minimalSynced.DeclareVariablePosition);
        Assert.False(minimalSynced.SmartEnterOmitNextVariable);

        var overridden =
            ProductSettings.Parse(
                """
        {
          "codeStyle": {
            "preset": "full",
            "rules": {
              "option-explicit": { "enabled": false },
              "declaration-placement": { "enabled": true, "options": { "position": "aboveUsage" } },
              "next-variable": { "enabled": true, "options": { "style": "explicit" } }
            }
          }
        }
        """
            ).CodeStyle!;
        var ovSynced = ProductSettings.DeriveRuleSyncedSettings(overridden);
        Assert.False(ovSynced.InsertOptionExplicit);
        Assert.Equal("aboveUsage", ovSynced.DeclareVariablePosition);
        Assert.False(ovSynced.SmartEnterOmitNextVariable);

        // Disabled declaration-placement must not leak stale position="aboveUsage".
        var disabledDecl =
            ProductSettings.Parse(
                """
        {
          "codeStyle": {
            "preset": "default",
            "rules": {
              "declaration-placement": { "enabled": false, "options": { "position": "aboveUsage" } }
            }
          }
        }
        """
            ).CodeStyle!;
        Assert.Equal("top", ProductSettings.DeriveRuleSyncedSettings(disabledDecl).DeclareVariablePosition);

        // Paused master switch (Enabled=false) stands down all rule-synced overrides.
        var pausedFull = new CodeStyleSettings
        {
            Enabled = false,
            Preset = "full"
        };
        var pausedSynced = ProductSettings.DeriveRuleSyncedSettings(pausedFull);
        Assert.False(pausedSynced.InsertOptionExplicit);
        Assert.Equal("top", pausedSynced.DeclareVariablePosition);
        Assert.False(pausedSynced.SmartEnterOmitNextVariable);

        Assert.False(ProductSettings.Default.CodeStyleWelcomeDismissed);
        var dismissedJson = (ProductSettings.Default with { CodeStyleWelcomeDismissed = true }).ToJson();
        Assert.Contains("\"codeStyle.welcomeDismissed\": true", dismissedJson, StringComparison.Ordinal);
        var roundTripped = ProductSettings.Parse(dismissedJson);
        Assert.True(roundTripped.CodeStyleWelcomeDismissed);
    }

    [Fact]
    public void HighlightOccurrencesDefaultsToTrueAndRoundTrips()
    {
        Assert.True(ProductSettings.Default.HighlightOccurrences);

        var disabled = ProductSettings.Parse("{ \"editor.highlightOccurrences\": false }");
        Assert.False(disabled.HighlightOccurrences);

        var json = disabled.ToJson();
        Assert.Contains("\"editor.highlightOccurrences\": false", json, StringComparison.Ordinal);
        Assert.False(ProductSettings.Parse(json).HighlightOccurrences);

        var enabled = ProductSettings.Parse("{ \"editor.highlightOccurrences\": true }");
        Assert.True(enabled.HighlightOccurrences);
    }
}
