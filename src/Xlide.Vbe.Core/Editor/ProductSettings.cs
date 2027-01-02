using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// The developer's choices, named key for key after the companion editor's own settings so the
/// two products describe the same behaviour in the same words. Everything has a default worth
/// shipping; a settings file is something a developer grows, never something they need.
/// </summary>
public sealed record ProductSettings
{
    /*
     * THE PROPERTIES ARE `set`, NOT `init`, AND THAT IS LOAD-BEARING.
     *
     * An init-only property can only be assigned in an object initializer, so the JSON source
     * generator has to set every one of them at construction - passing `default` for each key
     * the document does not mention. That silently clobbers the initializers below: a file
     * naming only `format.indentSize` produced FALSE for every boolean in this record, because
     * `default(bool)` is false and the "= true" beside it never survived.
     *
     * Nobody saw it for as long as every key was in every file. It surfaced the moment a
     * setting was ADDED - the designer grid, 2026-08-16 - which read back as off, at a
     * two-point spacing, on a machine whose settings file predated it by an hour. Every
     * developer with an older file was in that case, for every boolean.
     *
     * With settable properties the generator constructs first and assigns only what the
     * document names, so an absent key keeps the value written here. A record with setters is
     * a small ugliness; a settings type that cannot be added to is a larger one.
     */

    /// <summary>
    /// Smart Enter and block-snippet layout: "comfy" opens spacer lines around the editable
    /// body, "compact" places the body directly above the closer.
    /// </summary>
    [JsonPropertyName("editor.blockLayout")]
    public string BlockLayout { get; set; } = "comfy";

    /// <summary>Enter at the end of a whole-line comment continues the apostrophes.</summary>
    [JsonPropertyName("editor.continueCommentOnNewline")]
    public bool ContinueCommentOnNewline { get; set; } = true;

    /// <summary>A continued comment also mirrors the spaces after the apostrophes.</summary>
    [JsonPropertyName("editor.mirrorCommentSpacing")]
    public bool MirrorCommentSpacing { get; set; } = true;

    /// <summary>
    /// A module xlide creates - the Insert menu, or the api's component add - starts with
    /// Option Explicit. On by default because the analyzer's own option-explicit-missing rule
    /// is, so without this the product created modules it immediately flagged. Composes with
    /// the VBE's own Require Variable Declaration: a module the editor already decorated is
    /// left alone. Restore never seeds - it recreates what was recorded, and nothing else.
    /// </summary>
    [JsonPropertyName("editor.insertOptionExplicit")]
    public bool InsertOptionExplicit { get; set; } = true;

    /// <summary>
    /// The lenses above procedures: Run test and Debug test over a test, and over every
    /// procedure a count of the places that use it. On by default; off draws nothing and asks
    /// the analysis nothing, for a developer who wants the text and only the text.
    /// </summary>
    [JsonPropertyName("editor.codeLens")]
    public bool CodeLens { get; set; } = true;

    /// <summary>
    /// Vim's modes and keys in the code editors (#173). Off by default: it changes what every
    /// plain key means, so it is on only for the developer who asked for it.
    /// </summary>
    [JsonPropertyName("editor.vimMode")]
    public bool VimMode { get; set; }

    /// <summary>
    /// The minimap at the right of every code editor (#283): the outline of the whole module with
    /// the visible part marked. On by default. One setting for every editor group, so hiding it
    /// hides it in each one and in each one opened after, and the file keeps the choice across a
    /// reload of the page and a restart of Office.
    /// </summary>
    [JsonPropertyName("editor.minimap")]
    public bool Minimap { get; set; } = true;

    /// <summary>
    /// Highlights other matching occurrences of the word under the cursor or selection in the
    /// current module (#609). On by default; off disables automatic word and selection
    /// occurrence highlighting while leaving explicit Find (Ctrl+F) highlights unaffected.
    /// </summary>
    [JsonPropertyName("editor.highlightOccurrences")]
    public bool HighlightOccurrences { get; set; } = true;

    /// <summary>
    /// Custom monospace font family for code editors (#462). Empty uses XLIDE's default stack
    /// ("Cascadia Mono", Consolas, "Courier New", monospace).
    /// </summary>
    [JsonPropertyName("editor.fontFamily")]
    public string EditorFontFamily { get; set; } = string.Empty;

    /// <summary>Maximum length accepted for <see cref="EditorFontFamily"/>.</summary>
    public const int MaximumFontFamilyLength = 128;

    /// <summary>
    /// Ordered command ids pinned by the user to the custom toolbar tray (#463). Empty or null
    /// leaves the default toolbar strip untouched with only the '+' picker button.
    /// </summary>
    [JsonPropertyName("toolbar.pinnedCommands")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public List<string>? ToolbarPinnedCommands { get; set; }

    /// <summary>Maximum number of pinned commands stored in <see cref="ToolbarPinnedCommands"/>.</summary>
    public const int MaximumPinnedCommands = 40;

    /// <summary>
    /// Custom keyboard shortcut overrides keyed by command id (#477). Values are canonical
    /// shortcut strings (for example "Ctrl+Alt+C") or empty string to unbind a default shortcut.
    /// </summary>
    [JsonPropertyName("editor.keybindings")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Dictionary<string, string>? EditorKeybindings { get; set; }

    /// <summary>Maximum number of custom keybinding entries stored in <see cref="EditorKeybindings"/>.</summary>
    public const int MaximumKeybindings = 120;

    /// <summary>
    /// Visual style of editor indentation guides: "solid" (default), "dashed" (dashed inactive
    /// guides with solid active-block guide), "dotted", or "off" (#465).
    /// </summary>
    [JsonPropertyName("editor.indentGuideStyle")]
    public string IndentGuideStyle { get; set; } = "solid";

    /// <summary>
    /// Word navigation style for Ctrl+Right / Ctrl+Left and Ctrl+Shift+Right / Ctrl+Shift+Left (#634):
    /// "wordStart" (default, Windows / VBE start-of-word stops, landing before indentation's first
    /// token and treating comment apostrophes as distinct stops) or "wordEnd" (VS Code / Monaco
    /// end-of-next-word stops).
    /// </summary>
    [JsonPropertyName("editor.wordNavigation")]
    public string WordNavigation { get; set; } = "wordStart";

    /// <summary>
    /// Controls when Quick Info opens on mouse hover in code editors (#675):
    /// "always" (default, mouse hover opens Quick Info in both Design Mode and Break Mode),
    /// "breakOnly" (mouse hover opens Quick Info only while paused in Break Mode, matching native VBE),
    /// or "never" (mouse hover never opens Quick Info). Explicit Ctrl+I always works in every mode.
    /// </summary>
    [JsonPropertyName("editor.hoverPopup")]
    public string HoverPopup { get; set; } = "always";

    /// <summary>
    /// The size of the code text, as a percentage (#184, #201): the code editors and the
    /// designer's markup. 100 is the 13 pixels the editor was fixed at before there was a
    /// setting. A percentage and not a pixel count because that is how the size is changed -
    /// Ctrl and the wheel, a step at a time, with the figure on the status bar as Excel has it.
    /// The panes around the code keep their own sizes.
    /// </summary>
    [JsonPropertyName("editor.zoom")]
    public int EditorZoom { get; set; } = DefaultEditorZoom;

    /// <summary>What <see cref="EditorZoom"/> is until somebody changes it.</summary>
    public const int DefaultEditorZoom = 100;

    /// <summary>The smallest code text offered: below it the glyphs stop being legible.</summary>
    public const int MinimumEditorZoom = 50;

    /// <summary>The largest code text offered: above it a line holds too little to work in.</summary>
    public const int MaximumEditorZoom = 300;

    /// <summary>
    /// The size of the text everywhere that is not the code, in pixels (#202): the Project
    /// Explorer, the panes, the menus, the tabs, the status bar, every dialog and the Object
    /// Browser. 12 is what most of that text was fixed at. The whole interface scales with it -
    /// rows, icons and spacing as well as the letters - and the code text does not: that has its
    /// own zoom.
    /// </summary>
    [JsonPropertyName("ui.fontSize")]
    public int UiFontSize { get; set; } = DefaultUiFontSize;

    /// <summary>What <see cref="UiFontSize"/> is until somebody changes it.</summary>
    public const int DefaultUiFontSize = 12;

    /// <summary>The smallest interface text offered.</summary>
    public const int MinimumUiFontSize = 9;

    /// <summary>The largest: beyond it an ordinary window has no room left for the code.</summary>
    public const int MaximumUiFontSize = 20;

    /// <summary>How much the interface is scaled by, 1 at the default size.</summary>
    [JsonIgnore]
    public double UiScale => (double)UiFontSize / DefaultUiFontSize;

    /// <summary>
    /// Separate text size in pixels for docked tool panes (Immediate, Locals, Watch, Problems,
    /// Tests, Changes, Source Control, Tags, Bookmarks, Regions, Breakpoints, Call Stack, Call
    /// Hierarchy, and Profiler) (#506). Zero means follow
    /// <see cref="UiFontSize"/>; positive values are clamped to
    /// <see cref="MinimumToolPaneFontSize"/>..<see cref="MaximumToolPaneFontSize"/>.
    /// </summary>
    [JsonPropertyName("ui.toolPaneFontSize")]
    public int ToolPaneFontSize { get; set; }

    /// <summary>The smallest tool pane text size offered.</summary>
    public const int MinimumToolPaneFontSize = 9;

    /// <summary>The largest tool pane text size offered.</summary>
    public const int MaximumToolPaneFontSize = 24;

    /// <summary>
    /// The explorer's tree follows the editor: switching tabs unfolds that module's procedures,
    /// opens its ancestor folders (with sibling-folder folding governed by
    /// <see cref="ExplorerFolderAutoCollapse"/>, #23, #562), and folds away when the last tab
    /// closes. Off leaves the tree entirely to the hand that opened it.
    /// </summary>
    [JsonPropertyName("explorer.treeFollowsEditor")]
    public bool TreeFollowsEditor { get; set; } = true;

    /// <summary>
    /// How the explorer lays a workbook out: "tree" is the flat list of modules by kind, "type"
    /// groups modules into native VBE-style type buckets (Microsoft Excel Objects, Forms, Modules,
    /// Class Modules, etc., #631), and "folders" groups them by the <c>'@Folder("Parent.Child")</c>
    /// annotation each module carries, the Rubberduck convention (#23). The three are tabs at the
    /// top of the pane; this is which one is showing, and it persists across sessions.
    /// </summary>
    [JsonPropertyName("explorer.view")]
    public string ExplorerView { get; set; } = "tree";

    /// <summary>
    /// How an unfolded module lists its members: "code" in the order they are written, "name"
    /// alphabetically, "kind" by kind, or "visibility" (Public, Friend, Private).
    /// A property's Get, Let and Set sit together under every order (#92).
    /// </summary>
    [JsonPropertyName("explorer.sort")]
    public string ExplorerSort { get; set; } = "code";

    /// <summary>
    /// Hides the red diagnostic problem count badges on Explorer rows while keeping the Problems pane active (#470).
    /// </summary>
    [JsonPropertyName("explorer.hideProblemBadges")]
    public bool ExplorerHideProblemBadges { get; set; }

    /// <summary>
    /// Hides the diagnostic problem count badges on editor tabs while keeping the Problems pane active (#470).
    /// </summary>
    [JsonPropertyName("editor.hideTabProblemBadges")]
    public bool EditorHideTabProblemBadges { get; set; }

    /// <summary>
    /// Pane identifiers whose tab count badges are hidden (e.g. "problems", "tags", "bookmarks",
    /// "regions", "breakpoints", "callstack").
    /// </summary>
    [JsonPropertyName("ui.hiddenPaneBadges")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public List<string>? HiddenPaneBadges { get; set; }

    /// <summary>
    /// Enables native VBE-style single-buffer free-edit mode in the Immediate pane (#471).
    /// </summary>
    [JsonPropertyName("immediate.freeEditMode")]
    public bool ImmediateFreeEditMode { get; set; }

    /// <summary>
    /// When Smart Enter closes a For / For Each loop, inserts plain `Next` instead of `Next &lt;var&gt;` (#472).
    /// </summary>
    [JsonPropertyName("smartEnter.omitNextVariable")]
    public bool SmartEnterOmitNextVariable { get; set; }

    /// <summary>
    /// When pressing Enter after `On Error Resume Next`, inserts a blank line followed by `On Error GoTo 0` (#472).
    /// </summary>
    [JsonPropertyName("smartEnter.autoOnErrorGoto0")]
    public bool SmartEnterAutoOnErrorGoto0 { get; set; }

    /// <summary>
    /// Automatically aligns `As` keywords in declarations and multi-line parameter lists on line commit and Format Document (#468).
    /// </summary>
    [JsonPropertyName("format.autoAlignAsKeywords")]
    public bool AutoAlignAsKeywords { get; set; }

    /// <summary>
    /// Where the "Declare '&lt;var&gt;' As &lt;Type&gt; in this procedure" quick fix inserts its
    /// `Dim` statement (#540): "top" (default, below existing declarations) or "aboveUsage"
    /// (directly above the first usage of the undeclared variable in the procedure).
    /// </summary>
    [JsonPropertyName("editor.declareVariablePosition")]
    public string DeclareVariablePosition { get; set; } = "top";

    /// <summary>
    /// Legacy boolean flag for pinning PERSONAL.XLSB to the bottom of the Explorer tree (#470).
    /// Superseded by <see cref="ExplorerPersonalWorkbookMode"/> (#514) and kept synchronized for
    /// backward compatibility.
    /// </summary>
    [JsonPropertyName("explorer.pinPersonalToBottom")]
    public bool ExplorerPinPersonalToBottom { get; set; } = true;

    /// <summary>
    /// Controls how startup and personal projects (any file in Excel's XLSTART or alternate
    /// startup folder, or Word's STARTUP folder and Normal template) appear in the Explorer and
    /// UI surface (#514, #566): "noChange" (normal order and expansion), "pinToBottom" (pinned
    /// at the bottom and auto-collapsed), or "hidden" (completely hidden from the surface).
    /// </summary>
    [JsonPropertyName("explorer.personalWorkbookMode")]
    public string ExplorerPersonalWorkbookMode { get; set; } = "pinToBottom";

    /// <summary>
    /// Controls how Explorer collapses sibling folders when a module is expanded or followed (#562):
    /// "keepOpen" (default, never auto-collapse sibling folders), "onEditorFollow" (collapse only
    /// when automatically following editor tab switches, never on manual Explorer clicks), or
    /// "always" (collapse sibling folders on any module expansion or follow).
    /// </summary>
    [JsonPropertyName("explorer.folderAutoCollapse")]
    public string ExplorerFolderAutoCollapse { get; set; } = "keepOpen";

    /// <summary>
    /// Controls how Explorer collapses other expanded modules when a module is expanded or followed (#579):
    /// "always" (default, single-module accordion), "onEditorFollow" (collapse other modules only
    /// when automatically following editor tab switches, keeping them open on manual Explorer clicks),
    /// or "keepOpen" (keep previously expanded modules open across both manual clicks and editor follow).
    /// </summary>
    [JsonPropertyName("explorer.moduleAutoCollapse")]
    public string ExplorerModuleAutoCollapse { get; set; } = "always";

    /// <summary>
    /// Controls what the docked Call Stack pane displays in Break Mode (#560):
    /// "current" (default, active stopped procedure only) or "fullChain" (full native VBE
    /// caller chain probed invisibly on break, with click-to-jump to caller lines).
    /// </summary>
    [JsonPropertyName("debug.callStackMode")]
    public string CallStackMode { get; set; } = "current";

    /// <summary>
    /// Whether the Outline pane automatically expands the active member (procedure, Enum, or Type)
    /// when the editor caret moves inside it.
    /// </summary>
    [JsonPropertyName("outline.autoExpand")]
    public bool OutlineAutoExpand { get; set; } = true;

    /// <summary>
    /// Saving the workbook first writes every module's attribute annotations into its attributes
    /// ('@PredeclaredId, '@Description and the rest), and so does importing a module. On by
    /// default, because an annotation the developer typed is what they meant the module to be,
    /// and the save is the moment the module is committed. Off leaves the drift in the Problems
    /// pane with its quick fix, for whoever wants to choose the moment.
    /// </summary>
    [JsonPropertyName("attributes.applyOnSave")]
    public bool ApplyAttributesOnSave { get; set; } = true;

    /// <summary>
    /// One indent level, in spaces. Governs the EDITOR's own indentation, what smart Enter
    /// leaves behind, and Format Module - which used to be three different behaviours from one
    /// name (2026-08-08).
    /// </summary>
    [JsonPropertyName("format.indentSize")]
    public int FormatIndentSize { get; set; } = 4;

    /// <summary>
    /// Full VBA Code Style configuration (presets, per-rule enablement/options,
    /// and selective auto-styling triggers for Save, Enter line-commit, and Quick Fix) (#570).
    /// Null until configured; when null, the editor derives defaults from the "default" preset
    /// plus legacy <see cref="FormatIndentSize"/> and <see cref="AutoAlignAsKeywords"/>.
    /// </summary>
    [JsonPropertyName("codeStyle")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public CodeStyleSettings? CodeStyle { get; set; }

    // THERE IS NO "indent with tabs" SETTING, and there cannot be a working one.
    //
    // VBA's code store will not hold a tab character. The editor expands every one it is handed
    // to the next four-column stop, on both write paths this product uses and mid-line as well as
    // leading: "    Dim n\tAs Long" is read back as "    Dim n   As Long" (measured 2026-08-07).
    //
    // So the setting could only ever have been half honoured. The page indented with tabs, the
    // workbook held spaces, and the two disagreed for as long as the module stayed open, which is
    // the one thing a surface covering the host's own editor must never do. It was removed on the
    // developer's call the day it was measured; a `format.useTabs` left in an older settings file
    // is ignored rather than read.
    //
    // Indentation is spaces, FormatIndentSize of them, and Backspace in a line's leading
    // whitespace takes back a whole level of them.

    // THERE IS NO "canonical keywords" SETTING, and there cannot be a working one. Two paths
    // canonicalise keywords before the formatter is ever asked and neither consults a setting: the
    // HOST respells them as it takes a module, and the page recases every touched line 200ms after
    // it settles. Typing `public sub go()` with the switch OFF still produced `Public Sub go()`
    // (2026-08-09). Formatting still respells, always; the switch promised what it could not
    // deliver. A `format.canonicalKeywords` in an older settings file is ignored rather than read.

    /// <summary>
    /// What the form designer's canvas snaps POINTER gestures to: "grid", "objects" or "off".
    ///
    /// One or the other, never both. They collide when they disagree - a control near a
    /// neighbour's edge and near a grid line has two right answers and takes whichever the code
    /// asked first, which reads as a designer that cannot make up its mind (the owner,
    /// 2026-08-16: "looks like snap to grid mode, and snap to object mode collide... should we
    /// have it be either or (or neither)").
    ///
    /// "grid" is the editor's own Align Controls to Grid and the default for that reason.
    /// "objects" is the design-surface behaviour: edges and centres of the neighbours sharing a
    /// container, with a guide drawn where the gesture lines up.
    ///
    /// The KEYBOARD is never snapped, whichever this says. Arrows and Shift+arrows move by a
    /// single point, because the hand that reaches for them has already decided that neither the
    /// grid nor the neighbours are where they want the thing - and a nudge that jumps six points
    /// is not a nudge. Holding ALT escapes whichever mode is on, for one gesture.
    /// </summary>
    [JsonPropertyName("designer.snap")]
    public string DesignerSnap { get; set; } = "grid";

    /// <summary>The grid's spacing in POINTS, the designer's own unit. Six, as the editor's
    /// Options dialog ships it. Read only in "grid" mode.</summary>
    [JsonPropertyName("designer.gridSize")]
    public int DesignerGridSize { get; set; } = 6;

    /// <summary>
    /// The editor's colours: "system" follows Windows' app mode (Settings, Personalization,
    /// Colors), "light" and "dark" hold one whatever Windows says (#114), and so does each of
    /// <see cref="ColorThemes"/> (#265). "high-contrast" follows Windows as "system" does, and
    /// comes to the high contrast theme for that mode. The title bar follows the same choice as
    /// the page.
    /// </summary>
    [JsonPropertyName("appearance.theme")]
    public string Theme { get; set; } = "system";

    /// <summary>
    /// The color themes by the name the setting holds. All of them are dark but
    /// <see cref="LightColorTheme"/>. The colours
    /// themselves are the page's (ui/editor/src/palettes.ts); this is only which names are
    /// kept, and the page's test reads this list and refuses a difference between the two.
    /// </summary>
    public static readonly IReadOnlyList<string> ColorThemes = [
        "dracula", "ember", "forest", "harbor", "midnight", "monokai", "nord", "one-dark", "orchid", "royal-blue",
        "solarized-dark", "ayu-dark", "ayu-light", "ayu-mirage", "catppuccin-latte", "catppuccin-macchiato",
        "catppuccin-mocha", "cobalt-blue", "everforest-dark", "everforest-light", "gruvbox-dark", "gruvbox-light",
        "horizon-dark", "kanagawa-lotus", "kanagawa-wave", "material-palenight", "night-owl", "night-owl-light",
        "one-dark-classic", "one-dark-pro", "one-light", "poimandres", "primer-dark", "primer-light", "rose-pine",
        "rose-pine-dawn", "shades-of-purple", "solarized-light", "synthwave-neon", "tokyo-night", "tokyo-night-light",
        "vesper", "winter-blue", "winter-light", "aqua-orange", "black-gold", "black-orange", "black-red",
        "black-silver", "blue-gold", "blue-red", "blue-silver", "blue-white", "brown-gold", "brown-orange",
        "burgundy-gold", "crimson-silver", "forest-white", "green-gold", "navy-cyan", "navy-lime", "navy-orange",
        "navy-red", "navy-silver", "pewter-red", "powder-blue-gold", "purple-black", "purple-gold", "red-gold",
        "red-white", "sky-blue-black", "teal-gold", "teal-silver", "high-contrast-dark", "high-contrast-light"
    ];

    /// <summary>The high-contrast color theme whose ground is light.</summary>
    public const string LightColorTheme = "high-contrast-light";

    /// <summary>All built-in color themes whose ground is light (#510).</summary>
    public static readonly IReadOnlyList<string> LightColorThemes = [
        "ayu-light", "catppuccin-latte", "everforest-light", "gruvbox-light", "kanagawa-lotus", "night-owl-light",
        "one-light", "primer-light", "rose-pine-dawn", "solarized-light", "tokyo-night-light", "winter-light",
        LightColorTheme
    ];

    /// <summary>The high contrast choice that follows Windows' app mode.</summary>
    public const string ContrastFollowsWindows = "high-contrast";

    /// <summary>Prefix for user-defined custom theme ids stored in <see cref="CustomThemes"/> (#473).</summary>
    public const string CustomThemePrefix = "custom:";

    /// <summary>User-defined custom color themes keyed by slug id (#473).</summary>
    [JsonPropertyName("appearance.customThemes")]
    public Dictionary<string, CustomThemeDefinition>? CustomThemes { get; set; }

    private static string NormalizeTheme(string? theme, Dictionary<string, CustomThemeDefinition>? customThemes)
    {
        var name = theme
            ?.Trim()
            .ToLowerInvariant();

        if (name is "light" or "dark" or ContrastFollowsWindows || (name is not null && ColorThemes.Contains(name)))
        {
            return name;
        }

        if (
            name is not null
                && name.StartsWith(CustomThemePrefix, StringComparison.Ordinal)
                && customThemes is not null
        )
        {
            var slug = name[CustomThemePrefix.Length..];

            if (customThemes.ContainsKey(slug))
            {
                return name;
            }
        }

        return "system";
    }

    /// <summary>
    /// Whether the editor asks GitHub for the newest release when it opens, once per Office
    /// session, and offers it when it is newer than this build. On by default, because the
    /// installer carries no code signature and a developer on an old build has no other way to
    /// hear that a fix shipped. Off asks nothing; Check for updates on the wrench menu still
    /// does, by hand.
    /// </summary>
    [JsonPropertyName("update.checkOnStart")]
    public bool UpdateCheckOnStart { get; set; } = true;

    /// <summary>
    /// Which code decides what an import or export will do: "xlide" or "builtIn".
    ///
    /// "xlide" runs the companion editor's own planner inside the engine, so both products make
    /// identical decisions about file names, module kinds and what counts as a change, and a fix
    /// to it fixes both. It is the default for that reason. "builtIn" works it out inside the
    /// add-in, which needs no engine and keeps import and export working when the engine is not
    /// running.
    /// </summary>
    [JsonPropertyName("sync.engine")]
    public string SyncEngine { get; set; } = "xlide";

    /// <summary>
    /// Machine-wide analyzer rule severity overrides, keyed by the rule's stable diagnostic
    /// code - the same key and vocabulary as the companion editor's
    /// `xlide.analysis.ruleSeverityOverrides`, so a team can carry one convention across both.
    ///
    /// The values are GUARDED BY THE ANALYZER, not by this record: a warning or information
    /// rule may be set to "off"; a rule whose default severity is error may at most be
    /// downgraded to "warning", and only where the analyzer marks that safe. An entry the
    /// analyzer does not allow is carried in the file but changes nothing - the guard lives in
    /// one place, upstream, and this record does not restate it because a restatement is a
    /// second copy that drifts.
    ///
    /// Machine-wide means this user on this machine: the file lives in user space and every
    /// workbook and session reads it. Suppressing one finding at one line is a different tool -
    /// the inline `' @xlide-analysis-disable-*` comments, which travel with the code.
    /// </summary>
    [JsonPropertyName("analysis.ruleSeverityOverrides")]
    public Dictionary<string, string>? AnalysisRuleSeverityOverrides { get; set; }

    /// <summary>
    /// The xlide api: the local, token-gated door an agent drives this session through.
    ///
    /// THREE STATES, AND THE THIRD ONE IS THE POINT. Null means "whatever this build defaults
    /// to" - on in a dev build, where the harness IS the reason the build exists, and off in a
    /// shipped one, where a door nobody asked for should not be listening. True and false are a
    /// developer having answered the question, and their answer holds in either build.
    ///
    /// It is a capability rather than a preference, which is why it is not in the settings
    /// dialog: it is turned on from the agent card, next to the address it hands out.
    /// </summary>
    [JsonPropertyName("api.enabled")]
    public bool? ApiEnabled { get; set; }

    /// <summary>
    /// Projects excluded from linting, Problems, and test discovery/support (#344): full paths for
    /// saved workbooks or add-ins (such as FUNCRES.XLAM), or bare file/project names. They remain
    /// visible (dimmed) in the explorer so the developer can still browse or un-ignore them.
    /// </summary>
    [JsonPropertyName("projects.ignored")]
    public List<string>? IgnoredProjects { get; set; }

    /// <summary>
    /// Explicit display language chosen by the developer (one of <see cref="SupportedLanguages"/>),
    /// or empty when no explicit choice has been saved yet.
    /// </summary>
    [JsonPropertyName("language")]
    public string Language { get; set; } = "";

    /// <summary>Whether the startup localization announcement dialog has been dismissed.</summary>
    [JsonPropertyName("language.welcomeDismissed")]
    public bool LanguageWelcomeDismissed { get; set; }

    /// <summary>Whether the startup Code Style announcement dialog has been dismissed.</summary>
    [JsonPropertyName("codeStyle.welcomeDismissed")]
    public bool CodeStyleWelcomeDismissed { get; set; }

    /// <summary>The active language code used by the UI and analyzer ("en" until explicitly set).</summary>
    [JsonIgnore]
    public string EffectiveLanguage =>
        NormalizeLanguage(Language) is { Length: > 0 } explicitLanguage ? explicitLanguage : "en";

    /// <summary>
    /// All 24 supported XLIDE language codes, sorted A to Z by English language name:
    /// Bengali, Egyptian Arabic, English, French, German, Hausa, Hebrew, Hindi,
    /// Indonesian, Italian, Japanese, Korean, Mandarin Chinese (Simplified),
    /// Mandarin Chinese (Traditional), Marathi, Nigerian Pidgin, Portuguese,
    /// Russian, Spanish, Standard Arabic, Swahili, Telugu, Urdu, Vietnamese.
    /// </summary>
    public static readonly IReadOnlyList<string> SupportedLanguages = [
        "bn", "arz", "en", "fr", "de", "ha", "he", "hi", "id", "it", "ja", "ko", "zh-cn", "zh-tw", "mr", "pcm", "pt-br",
        "ru", "es", "ar", "sw", "te", "ur", "vi"
    ];

    /// <summary>
    /// Normalizes a raw BCP-47 language code to one of <see cref="SupportedLanguages"/>, or returns
    /// empty string when unset or unsupported.
    /// </summary>
    public static string NormalizeLanguage(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return "";
        }

        var cleaned = raw
            .Trim()
            .ToLowerInvariant()
            .Replace('_', '-');

        if (SupportedLanguages.Contains(cleaned))
        {
            return cleaned;
        }

        if (
            cleaned == "zh-hans"
            || cleaned.StartsWith("zh-hans-", StringComparison.Ordinal)
            || cleaned.StartsWith("zh-cn", StringComparison.Ordinal)
            || cleaned.StartsWith("zh-sg", StringComparison.Ordinal)
        )
        {
            return "zh-cn";
        }

        if (
            cleaned == "zh-hant"
            || cleaned.StartsWith("zh-hant-", StringComparison.Ordinal)
            || cleaned.StartsWith("zh-tw", StringComparison.Ordinal)
            || cleaned.StartsWith("zh-hk", StringComparison.Ordinal)
            || cleaned.StartsWith("zh-mo", StringComparison.Ordinal)
        )
        {
            return "zh-tw";
        }

        if (
            cleaned == "ar-eg"
            || cleaned.StartsWith("ar-eg-", StringComparison.Ordinal)
            || cleaned.StartsWith("arz-", StringComparison.Ordinal)
        )
        {
            return "arz";
        }

        if (cleaned == "pt" || cleaned.StartsWith("pt-", StringComparison.Ordinal))
        {
            return "pt-br";
        }

        if (cleaned == "iw" || cleaned.StartsWith("iw-", StringComparison.Ordinal))
        {
            return "he";
        }

        if (cleaned == "in" || cleaned.StartsWith("in-", StringComparison.Ordinal))
        {
            return "id";
        }

        var dash = cleaned.IndexOf('-');
        var primary = dash > 0 ? cleaned[..dash] : cleaned;

        if (primary == "zh")
        {
            return "zh-cn";
        }

        return SupportedLanguages.Contains(primary) ? primary : "";
    }

    public static ProductSettings Default { get; } = new();

    /// <summary>The settings with every value forced into its legal range.</summary>
    public ProductSettings Normalized()
    {
        var normalizedCustomThemes = NormalizeCustomThemes(CustomThemes);
        var normalizedPersonalMode = NormalizePersonalWorkbookMode(
            ExplorerPersonalWorkbookMode,
            ExplorerPinPersonalToBottom
        );
        return this with
        {
            // Lower-cased and sorted so the file is stable under hand edits and diffs read clean.
            // Unknown codes and values survive normalization on purpose: validation against the
            // catalog is the analyzer's, and a file written by a newer build must not be trimmed by
            // an older one reading it.
            AnalysisRuleSeverityOverrides = AnalysisRuleSeverityOverrides is { Count: > 0 } overrides
                ? overrides
                    .Where(entry => !string.IsNullOrWhiteSpace(entry.Key) && !string.IsNullOrWhiteSpace(entry.Value))
                    .GroupBy(
                        entry => entry.Key
                            .Trim()
                            .ToLowerInvariant(),
                        StringComparer.Ordinal
                    )
                    .OrderBy(group => group.Key, StringComparer.Ordinal)
                    .ToDictionary(
                        group => group.Key,
                        group => group
                            .Last()
                            .Value.Trim()
                            .ToLowerInvariant(),
                        StringComparer.Ordinal
                    )
                : null,
            IgnoredProjects = NormalizeIgnoredProjects(IgnoredProjects),
            BlockLayout = string.Equals(BlockLayout, "compact", StringComparison.OrdinalIgnoreCase)
                ? "compact"
                : "comfy",
            DeclareVariablePosition = string.Equals(
                DeclareVariablePosition,
                "aboveUsage",
                StringComparison.OrdinalIgnoreCase
            )
                ? "aboveUsage"
                : "top",
            FormatIndentSize = Math.Clamp(FormatIndentSize, 1, 8),
            CodeStyle = NormalizeCodeStyle(CodeStyle),
            // Zero is a settings file that names the key with nothing usable in it, not a request
            // for invisible text.
            EditorFontFamily = NormalizeFontFamily(EditorFontFamily),
            ToolbarPinnedCommands = NormalizePinnedCommands(ToolbarPinnedCommands),
            HiddenPaneBadges = NormalizeHiddenPaneBadges(HiddenPaneBadges),
            EditorKeybindings = NormalizeKeybindings(EditorKeybindings),
            IndentGuideStyle = NormalizeIndentGuideStyle(IndentGuideStyle),
            WordNavigation = NormalizeWordNavigation(WordNavigation),
            HoverPopup = NormalizeHoverPopup(HoverPopup),
            EditorZoom = EditorZoom <= 0
                ? DefaultEditorZoom
                : Math.Clamp(EditorZoom, MinimumEditorZoom, MaximumEditorZoom),
            UiFontSize = UiFontSize <= 0
                ? DefaultUiFontSize
                : Math.Clamp(UiFontSize, MinimumUiFontSize, MaximumUiFontSize),
            ToolPaneFontSize = ToolPaneFontSize <= 0
                ? 0
                : Math.Clamp(ToolPaneFontSize, MinimumToolPaneFontSize, MaximumToolPaneFontSize),
            DesignerGridSize = Math.Clamp(DesignerGridSize, 2, 24),
            DesignerSnap = DesignerSnap?.ToLowerInvariant() switch
            {
                "objects" => "objects",
                "off" => "off",
                _ => "grid"
            },
            Theme = NormalizeTheme(Theme, normalizedCustomThemes),
            CustomThemes = normalizedCustomThemes,
            SyncEngine = string.Equals(SyncEngine, "builtIn", StringComparison.OrdinalIgnoreCase) ? "builtIn" : "xlide",
            ExplorerView = NormalizeExplorerView(ExplorerView),
            ExplorerSort = ExplorerSort?.ToLowerInvariant() switch
            {
                "name" => "name",
                "kind" => "kind",
                "visibility" => "visibility",
                _ => "code"
            },
            ExplorerPersonalWorkbookMode = normalizedPersonalMode,
            ExplorerPinPersonalToBottom = string.Equals(
                normalizedPersonalMode,
                "pinToBottom",
                StringComparison.Ordinal
            ),
            ExplorerFolderAutoCollapse = ExplorerFolderAutoCollapse
                ?.Trim()
                .ToLowerInvariant() switch
            {
                "oneditorfollow" => "onEditorFollow",
                "always" => "always",
                _ => "keepOpen"
            },
            ExplorerModuleAutoCollapse = ExplorerModuleAutoCollapse
                ?.Trim()
                .ToLowerInvariant() switch
            {
                "keepopen" => "keepOpen",
                "oneditorfollow" => "onEditorFollow",
                _ => "always"
            },
            CallStackMode = string.Equals(CallStackMode?.Trim(), "fullChain", StringComparison.OrdinalIgnoreCase)
                ? "fullChain"
                : "current",
            Language = NormalizeLanguage(Language)
        };
    }

    /// <summary>
    /// Reads settings from their file's text. Anything unreadable - missing, empty, malformed,
    /// or holding the wrong shapes - answers the defaults, because a broken settings file must
    /// never be a broken editor.
    /// </summary>
    public static ProductSettings Parse(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return Default;
        }

        try
        {
            var parsed = JsonSerializer.Deserialize(json, ProductSettingsContext.Default.ProductSettings);

            if (parsed is null)
            {
                return Default;
            }

            if (
                !json.Contains("\"explorer.personalWorkbookMode\"", StringComparison.Ordinal)
                && json.Contains("\"explorer.pinPersonalToBottom\"", StringComparison.Ordinal)
            )
            {
                parsed = parsed with
                {
                    ExplorerPersonalWorkbookMode = parsed.ExplorerPinPersonalToBottom ? "pinToBottom" : "noChange"
                };
            }

            return parsed.Normalized();
        }

        catch (JsonException)
        {
            return Default;
        }
    }

    /// <summary>The file's text for these settings, stable and readable for hand edits.</summary>
    public string ToJson() => JsonSerializer.Serialize(Normalized(), ProductSettingsContext.Default.ProductSettings);

    /// <summary>
    /// Whether the given project matches any entry in <see cref="IgnoredProjects"/>.
    /// </summary>
    public bool IsProjectIgnored(string? projectId, string? displayName = null, string? projectName = null) =>
        IsProjectIgnored(IgnoredProjects, projectId, displayName, projectName);

    /// <summary>
    /// Whether <paramref name="name"/> is a generic host default VBA project name ("VBAProject"
    /// in Excel/Word/PowerPoint/Visio/Publisher or "Project" in Access) that nearly every file
    /// shares unless renamed. Matching such a name against <c>VBProject.Name</c> would silently
    /// ignore every open workbook (#567).
    /// </summary>
    public static bool IsGenericDefaultProjectName(string? name) =>
        string.Equals(name, "VBAProject", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "Project", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Whether the given project matches any entry in <paramref name="ignoredProjects"/>.
    /// Entries with a path separator match the full project path/id case-insensitively; bare
    /// entries match the file name, display name, or non-default VBA project name case-insensitively.
    /// </summary>
    public static bool IsProjectIgnored(
        IReadOnlyList<string>? ignoredProjects,
        string? projectId,
        string? displayName = null,
        string? projectName = null
    )
    {
        if (ignoredProjects is not { Count: > 0 })
        {
            return false;
        }

        var normalizedId = NormalizeProjectEntry(projectId);
        var idFileName = normalizedId is { Length: > 0 } ? FileNameOf(normalizedId) : null;
        var trimmedDisplay = displayName?.Trim();
        var trimmedProjectName = projectName?.Trim();

        foreach (var raw in ignoredProjects)
        {
            var entry = NormalizeProjectEntry(raw);

            if (entry is null)
            {
                continue;
            }

            if (normalizedId is not null && string.Equals(entry, normalizedId, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            // Bare entries (no path separator) also match file name, display name, or a custom
            // VBA project name so a user can ignore "FUNCRES.XLAM", "funcres", or an unsaved
            // workbook by name without a bare "VBAProject" entry ignoring every workbook (#567).
            if (entry.IndexOf('\\') < 0)
            {
                if (idFileName is not null && string.Equals(entry, idFileName, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                if (
                    trimmedDisplay is { Length: > 0 }
                    && string.Equals(entry, trimmedDisplay, StringComparison.OrdinalIgnoreCase)
                )
                {
                    return true;
                }

                if (
                    !IsGenericDefaultProjectName(entry)
                    && trimmedProjectName is { Length: > 0 }
                    && string.Equals(entry, trimmedProjectName, StringComparison.OrdinalIgnoreCase)
                )
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>Whether two ignored-project lists represent the same normalized set.</summary>
    public static bool SameIgnoredProjects(IReadOnlyList<string>? left, IReadOnlyList<string>? right)
    {
        var a = NormalizeIgnoredProjects(left);
        var b = NormalizeIgnoredProjects(right);

        if (a is null && b is null)
        {
            return true;
        }

        if (a is null || b is null || a.Count != b.Count)
        {
            return false;
        }

        for (var i = 0; i < a.Count; i++)
        {
            if (!string.Equals(a[i], b[i], StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Sanitizes a configured editor font family name so persisted values stay safe for CSS
    /// interpolation: strips quotes, CSS delimiters, and control characters, trims, and bounds length.
    /// </summary>
    public static string NormalizeFontFamily(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return string.Empty;
        }

        var buffer = new char[Math.Min(value.Length, MaximumFontFamilyLength)];
        var count = 0;

        foreach (var ch in value)
        {
            if (char.IsControl(ch) || ch is '"' or '\'' or ';' or '{' or '}' or '\\' or '<' or '>')
            {
                continue;
            }

            if (count >= buffer.Length)
            {
                break;
            }

            buffer[count++] = ch;
        }

        return new string(buffer, 0, count).Trim();
    }

    /// <summary>
    /// Normalizes <see cref="ToolbarPinnedCommands"/>: trims, strips control chars, deduplicates
    /// preserving order, and caps length to <see cref="MaximumPinnedCommands"/>.
    /// </summary>
    public static List<string>? NormalizePinnedCommands(IEnumerable<string>? entries)
    {
        if (entries is null)
        {
            return null;
        }

        var seen = new HashSet<string>(StringComparer.Ordinal);
        var result = new List<string>();

        foreach (var raw in entries)
        {
            var id = NormalizeCommandId(raw);

            if (id is null || !seen.Add(id))
            {
                continue;
            }

            result.Add(id);

            if (result.Count >= MaximumPinnedCommands)
            {
                break;
            }
        }

        return result.Count > 0 ? result : null;
    }

    /// <summary>
    /// Normalizes <see cref="HiddenPaneBadges"/>: lowercases, trims, validates pane identifiers,
    /// deduplicates, and sorts ordinally so settings files diff cleanly.
    /// </summary>
    public static List<string>? NormalizeHiddenPaneBadges(IEnumerable<string>? entries)
    {
        if (entries is null)
        {
            return null;
        }

        var seen = new HashSet<string>(StringComparer.Ordinal);
        var result = new List<string>();

        foreach (var raw in entries)
        {
            if (string.IsNullOrWhiteSpace(raw))
            {
                continue;
            }

            var id = raw
                .Trim()
                .ToLowerInvariant();

            if (id.Length == 0 || id.Length > 32)
            {
                continue;
            }

            var valid = true;

            foreach (var ch in id)
            {
                if (!((ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '-'))
                {
                    valid = false;
                    break;
                }
            }

            if (!valid || !seen.Add(id))
            {
                continue;
            }

            result.Add(id);

            if (result.Count >= 32)
            {
                break;
            }
        }

        if (result.Count == 0)
        {
            return null;
        }

        result.Sort(StringComparer.Ordinal);
        return result;
    }

    /// <summary>
    /// Normalizes <see cref="EditorKeybindings"/>: keeps valid command ids sorted deterministically
    /// with sanitized shortcut strings (empty string allowed to unbind a default shortcut).
    /// </summary>
    public static Dictionary<string, string>? NormalizeKeybindings(IReadOnlyDictionary<string, string>? entries)
    {
        if (entries is not { Count: > 0 })
        {
            return null;
        }

        var result = new Dictionary<string, string>(StringComparer.Ordinal);

        foreach (var pair in entries.OrderBy(entry => entry.Key, StringComparer.Ordinal))
        {
            var id = NormalizeCommandId(pair.Key);

            if (id is null)
            {
                continue;
            }

            result[id] = NormalizeKeybindingValue(pair.Value);

            if (result.Count >= MaximumKeybindings)
            {
                break;
            }
        }

        return result.Count > 0 ? result : null;
    }

    /// <summary>Normalizes <see cref="ExplorerView"/> to one of "tree", "type", or "folders".</summary>
    public static string NormalizeExplorerView(string? value) => value
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "type" => "type",
        "folders" => "folders",
        _ => "tree"
    };

    /// <summary>Normalizes <see cref="ExplorerPersonalWorkbookMode"/> to one of "noChange", "pinToBottom", or "hidden".</summary>
    public static string NormalizePersonalWorkbookMode(string? mode, bool legacyPinToBottom) => mode
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "nochange" => "noChange",
        "pintobottom" => "pinToBottom",
        "hidden" => "hidden",
        _ => legacyPinToBottom ? "pinToBottom" : "noChange"
    };

    public static string NormalizeIndentGuideStyle(string? value) => value
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "dashed" => "dashed",
        "dotted" => "dotted",
        "off" => "off",
        _ => "solid"
    };

    /// <summary>Normalizes <see cref="WordNavigation"/> to "wordStart" (Windows / VBE) or "wordEnd" (VS Code) (#634).</summary>
    public static string NormalizeWordNavigation(string? value) => value
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "wordend" or "vscode" or "end" => "wordEnd",
        _ => "wordStart"
    };

    /// <summary>Normalizes <see cref="HoverPopup"/> to "always", "breakOnly", or "never" (#675).</summary>
    public static string NormalizeHoverPopup(string? value) => value
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "breakonly" or "break" or "break-only" or "break_only" or "debug" or "debugonly" or "vbe" => "breakOnly",
        "never" or "off" or "false" or "disabled" or "manual" or "ctrl+i" or "keyboard" => "never",
        _ => "always"
    };

    private static string? NormalizeCommandId(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        var trimmed = value.Trim();

        if (trimmed.Length > 96)
        {
            return null;
        }

        foreach (var ch in trimmed)
        {
            if (char.IsControl(ch) || char.IsWhiteSpace(ch))
            {
                return null;
            }
        }

        return trimmed;
    }

    private static string NormalizeKeybindingValue(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return string.Empty;
        }

        var buffer = new char[Math.Min(value.Length, 48)];
        var count = 0;

        foreach (var ch in value)
        {
            if (char.IsControl(ch))
            {
                continue;
            }

            if (count >= buffer.Length)
            {
                break;
            }

            buffer[count++] = ch;
        }

        return new string(buffer, 0, count).Trim();
    }

    private static List<string>? NormalizeIgnoredProjects(IEnumerable<string>? entries)
    {
        if (entries is null)
        {
            return null;
        }

        var normalized = entries
            .Select(NormalizeProjectEntry)
            .Where(entry => entry is not null)
            .Select(entry => entry!)
            .GroupBy(entry => entry, StringComparer.OrdinalIgnoreCase)
            .OrderBy(group => group.Key, StringComparer.OrdinalIgnoreCase)
            .Select(group => group.First())
            .ToList();

        return normalized.Count > 0 ? normalized : null;
    }

    private static string? NormalizeProjectEntry(string? value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        return value
            .Trim()
            .Replace('/', '\\');
    }

    private static Dictionary<string, CustomThemeDefinition>? NormalizeCustomThemes(
        Dictionary<string, CustomThemeDefinition>? raw
    )
    {
        if (raw is null || raw.Count == 0)
        {
            return null;
        }

        var result = new Dictionary<string, CustomThemeDefinition>(StringComparer.Ordinal);

        foreach (var pair in raw.OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase))
        {
            if (result.Count >= 40)
            {
                break;
            }

            var slug = NormalizeThemeSlug(pair.Key);

            if (slug is null || pair.Value is null)
            {
                continue;
            }

            var name = NormalizeThemeDisplayName(pair.Value.Name, slug);
            var baseKind = string.Equals(pair.Value.Base, "light", StringComparison.OrdinalIgnoreCase)
                ? "light"
                : "dark";
            var accent = NormalizeHexColor(pair.Value.Accent) ?? string.Empty;

            Dictionary<string, CustomTokenStyle>? tokens = null;

            if (pair.Value.Tokens is { Count: > 0 })
            {
                tokens = new(StringComparer.Ordinal);

                foreach (var t in pair.Value.Tokens)
                {
                    if (string.IsNullOrWhiteSpace(t.Key) || t.Value is null)
                    {
                        continue;
                    }

                    var color = NormalizeHexColor(t.Value.Color);

                    if (color is null && !t.Value.Bold && !t.Value.Italic)
                    {
                        continue;
                    }

                    tokens[t.Key.Trim()] = new CustomTokenStyle
                    {
                        Color = color ?? string.Empty,
                        Bold = t.Value.Bold,
                        Italic = t.Value.Italic
                    };
                }

                if (tokens.Count == 0)
                {
                    tokens = null;
                }
            }

            Dictionary<string, string>? colors = null;

            if (pair.Value.Colors is { Count: > 0 })
            {
                colors = new(StringComparer.Ordinal);

                foreach (var c in pair.Value.Colors)
                {
                    if (string.IsNullOrWhiteSpace(c.Key))
                    {
                        continue;
                    }

                    var hex = NormalizeHexColor(c.Value, allowAlpha: true);

                    if (hex is not null)
                    {
                        colors[c.Key.Trim()] = hex;
                    }
                }

                if (colors.Count == 0)
                {
                    colors = null;
                }
            }

            result[slug] = new CustomThemeDefinition
            {
                Name = name,
                Base = baseKind,
                HighContrast = pair.Value.HighContrast,
                Accent = accent,
                Tokens = tokens,
                Colors = colors
            };
        }

        return result.Count > 0 ? result : null;
    }

    private static string? NormalizeThemeSlug(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var trimmed = raw
            .Trim()
            .ToLowerInvariant();

        if (trimmed.Length == 0 || trimmed.Length > 40)
        {
            return null;
        }

        foreach (var ch in trimmed)
        {
            var ok = (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '-';

            if (!ok)
            {
                return null;
            }
        }

        return trimmed;
    }

    private static string NormalizeThemeDisplayName(string? raw, string fallback)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return fallback;
        }

        var trimmed = raw.Trim();
        return trimmed.Length > 60 ? trimmed[..60] : trimmed;
    }

    private static string? NormalizeHexColor(string? raw, bool allowAlpha = false)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var trimmed = raw
            .Trim()
            .ToLowerInvariant();

        if (!trimmed.StartsWith('#'))
        {
            return null;
        }

        var hex = trimmed[1..];
        var validLength = hex.Length == 6 || (allowAlpha && hex.Length == 8);

        if (!validLength)
        {
            return null;
        }

        foreach (var ch in hex)
        {
            var isHex = (ch >= '0' && ch <= '9') || (ch >= 'a' && ch <= 'f');

            if (!isHex)
            {
                return null;
            }
        }

        return trimmed;
    }

    /// <summary>Prefix for user-defined custom Code Style preset ids stored in <see cref="CodeStyleSettings.CustomPresets"/> (#570).</summary>
    public const string CustomCodeStylePresetPrefix = "custom:";

    /// <summary>
    /// Normalizes a persisted <see cref="CodeStyleSettings"/> payload deterministically: validates
    /// master enabled state, preset (built-in or custom:&lt;slug&gt;), widths, indent style, line endings,
    /// hosts, rule overrides, cloned JSON option values, custom presets, and selective line-commit lists (#570).
    /// </summary>
    public static CodeStyleSettings? NormalizeCodeStyle(CodeStyleSettings? raw)
    {
        if (raw is null)
        {
            return null;
        }

        Dictionary<string, CodeStyleCustomPreset>? customPresets = null;

        if (raw.CustomPresets is { Count: > 0 })
        {
            customPresets = new(StringComparer.Ordinal);

            foreach (var pair in raw.CustomPresets.OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase))
            {
                if (customPresets.Count >= 32)
                {
                    break;
                }

                var slug = NormalizeCodeStyleSlug(pair.Key);

                if (slug is null || pair.Value is null)
                {
                    continue;
                }

                var normalizedPreset = NormalizeCustomCodeStylePreset(pair.Value);

                if (normalizedPreset is not null)
                {
                    customPresets[slug] = normalizedPreset;
                }
            }

            if (customPresets.Count == 0)
            {
                customPresets = null;
            }
        }

        var enabled = raw.Enabled;
        var rawPreset = raw.Preset
            ?.Trim()
            .ToLowerInvariant();
        string preset;

        if (rawPreset is "default" or "xlide")
        {
            preset = "default";
        }

        else if (rawPreset is "full" or "author")
        {
            preset = "full";
        }

        else if (rawPreset == "minimal")
        {
            preset = "minimal";
        }

        else if (rawPreset == "none")
        {
            preset = "default";
            enabled = false;
        }

        else if (
            rawPreset is not null
                && rawPreset.StartsWith(CustomCodeStylePresetPrefix, StringComparison.Ordinal)
                && customPresets is not null
        )
        {
            var slug = NormalizeCodeStyleSlug(rawPreset[CustomCodeStylePresetPrefix.Length..]);
            preset = slug is not null && customPresets.ContainsKey(slug)
                ? CustomCodeStylePresetPrefix + slug
                : "default";
        }

        else
        {
            preset = "default";
        }

        var basePreset = preset.StartsWith(CustomCodeStylePresetPrefix, StringComparison.Ordinal)
            && customPresets is not null
            && customPresets.TryGetValue(preset[CustomCodeStylePresetPrefix.Length..], out var activeCustom)
            ? activeCustom.Base
            : preset;

        var indentWidth = raw.IndentWidth <= 0 ? 4 : Math.Clamp(raw.IndentWidth, 1, 16);
        var indentStyle = string.Equals(raw.IndentStyle?.Trim(), "tab", StringComparison.OrdinalIgnoreCase)
            ? "tab"
            : "space";
        var tabWidth = raw.TabWidth <= 0 ? indentWidth : Math.Clamp(raw.TabWidth, 1, 16);
        var lineEnding = NormalizeCodeStyleLineEnding(raw.LineEnding, basePreset);
        var hosts = NormalizeCodeStyleHosts(raw.Hosts, basePreset);
        var rules = NormalizeCodeStyleRules(raw.Rules);
        var autoStyle = NormalizeCodeStyleAutoStyle(raw.AutoStyle);

        // One-time v1 -> v2 upgrade migration for existing Default-preset users (#673):
        // v1 persisted `onLineCommit: true, lineCommitRules: []` (or `onLineCommit: false` /
        // `["align-declarations"]`) while live recasing ran unconditionally. Union any active v1
        // rules with the four defaults once and stamp `SchemaVersion = 2` so any future explicit
        // opt-out is always preserved.
        if (raw.SchemaVersion < CurrentCodeStyleSchemaVersion && enabled && preset == "default")
        {
            var merged = new HashSet<string>(StringComparer.Ordinal);

            if (autoStyle.OnLineCommit && autoStyle.LineCommitRules is not null)
            {
                foreach (var code in autoStyle.LineCommitRules)
                {
                    merged.Add(code);
                }
            }

            foreach (var code in DefaultCodeStyleLineCommitRules)
            {
                merged.Add(code);
            }

            List<string> mergedList = [.. merged];
            mergedList.Sort(StringComparer.Ordinal);
            autoStyle = autoStyle with
            {
                OnLineCommit = true,
                LineCommitRules = mergedList
            };
        }

        return new CodeStyleSettings
        {
            SchemaVersion = CurrentCodeStyleSchemaVersion,
            Enabled = enabled,
            Preset = preset,
            IndentWidth = indentWidth,
            IndentStyle = indentStyle,
            TabWidth = tabWidth,
            LineEnding = lineEnding,
            Hosts = hosts,
            Rules = rules,
            AutoStyle = autoStyle,
            CustomPresets = customPresets
        };
    }

    private static string NormalizeCodeStyleBasePreset(string? raw) => raw
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "full" or "author" => "full",
        "minimal" => "minimal",
        _ => "default"
    };

    private static string NormalizeCodeStyleLineEnding(string? raw, string basePreset) => raw
        ?.Trim()
        .ToLowerInvariant() switch
    {
        "crlf" => "crlf",
        "lf" => "lf",
        "auto" => "auto",
        _ => basePreset == "full" ? "crlf" : "auto"
    };

    private static List<string> NormalizeCodeStyleHosts(List<string>? rawHosts, string basePreset)
    {
        if (rawHosts is null)
        {
            return basePreset == "full" ? ["excel", "word", "powerpoint", "access"] : ["excel"];
        }

        List<string> hosts = [];
        var seenHost = new HashSet<string>(StringComparer.Ordinal);

        foreach (var h in rawHosts)
        {
            var lower = h
                ?.Trim()
                .ToLowerInvariant();

            if (lower is "excel" or "word" or "powerpoint" or "access" && seenHost.Add(lower))
            {
                hosts.Add(lower);
            }
        }

        return hosts;
    }

    private static Dictionary<string, CodeStyleRuleOverride>? NormalizeCodeStyleRules(
        Dictionary<string, CodeStyleRuleOverride>? rawRules
    )
    {
        if (rawRules is not { Count: > 0 })
        {
            return null;
        }

        var rules = new Dictionary<string, CodeStyleRuleOverride>(StringComparer.Ordinal);

        foreach (var pair in rawRules.OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase))
        {
            if (rules.Count >= 64)
            {
                break;
            }

            var code = NormalizeCodeStyleSlug(pair.Key);

            if (code is null || pair.Value is null)
            {
                continue;
            }

            Dictionary<string, JsonElement>? options = null;

            if (pair.Value.Options is { Count: > 0 })
            {
                options = new(StringComparer.Ordinal);

                foreach (var opt in pair.Value.Options.OrderBy(kv => kv.Key, StringComparer.OrdinalIgnoreCase))
                {
                    if (options.Count >= 32)
                    {
                        break;
                    }

                    var optKey = NormalizeCodeStyleSlug(opt.Key);

                    if (optKey is null || !IsAllowedCodeStyleOptionValue(opt.Value))
                    {
                        continue;
                    }

                    options[optKey] = opt.Value.Clone();
                }

                if (options.Count == 0)
                {
                    options = null;
                }
            }

            rules[code] = new CodeStyleRuleOverride
            {
                Enabled = pair.Value.Enabled,
                Options = options
            };
        }

        return rules.Count > 0 ? rules : null;
    }

    /// <summary>Schema version for persisted Code Style config (v2 adds per-rule save/problem triggers and v1 Default Enter migration, #673).</summary>
    public const int CurrentCodeStyleSchemaVersion = 2;

    /// <summary>
    /// Default on-Enter auto-style rules for the vanilla VBE editing experience (#673):
    /// the four VBE-canonical, line-commit-safe rules enabled in the Default preset.
    /// </summary>
    public static readonly string[] DefaultCodeStyleLineCommitRules = [
        "identifier-case", "keyword-case", "spacing", "trailing-whitespace"
    ];

    /// <summary>All 25 fixable Code Style rule codes, used when upgrading legacy global formatOnSave=true (#673).</summary>
    public static readonly string[] AllFixableCodeStyleRules = [
        "align-declarations", "blank-lines", "call-keyword", "collapse-if", "comment-space", "continuation-indent",
        "date-literals", "declaration-placement", "end-of-file", "identifier-case", "indent", "keyword-case",
        "let-keyword", "line-endings", "next-variable", "numeric-literals", "one-declaration-per-line",
        "option-explicit", "rem-comments", "spacing", "split-statements", "statement-form", "trailing-comments",
        "trailing-whitespace", "wrap-lines"
    ];

    private static List<string> NormalizeCodeStyleRuleList(List<string>? rawList)
    {
        List<string> result = [];

        if (rawList is null || rawList.Count == 0)
        {
            return result;
        }

        var seen = new HashSet<string>(StringComparer.Ordinal);

        foreach (var entry in rawList)
        {
            var slug = NormalizeCodeStyleSlug(entry);

            if (slug is not null && seen.Add(slug))
            {
                result.Add(slug);

                if (result.Count >= 32)
                {
                    break;
                }
            }
        }

        result.Sort(StringComparer.Ordinal);
        return result;
    }

    private static CodeStyleAutoStyleSettings NormalizeCodeStyleAutoStyle(CodeStyleAutoStyleSettings? rawAuto)
    {
        if (rawAuto is null)
        {
            return new CodeStyleAutoStyleSettings
            {
                FormatOnSave = false,
                OnLineCommit = true,
                OnQuickFix = false,
                LineCommitRules = [.. DefaultCodeStyleLineCommitRules],
                SaveRules = [],
                ProblemRules = []
            };
        }

        List<string> commitRules;

        if (rawAuto.LineCommitRules is null)
        {
            commitRules = [.. DefaultCodeStyleLineCommitRules];
        }

        else
        {
            commitRules = NormalizeCodeStyleRuleList(rawAuto.LineCommitRules);
        }

        List<string> saveRules;
        bool formatOnSave;

        if (rawAuto.SaveRules is not null)
        {
            saveRules = NormalizeCodeStyleRuleList(rawAuto.SaveRules);
            formatOnSave = rawAuto.FormatOnSave && saveRules.Count > 0;
        }

        else if (rawAuto.FormatOnSave)
        {
            saveRules = [.. AllFixableCodeStyleRules];
            formatOnSave = true;
        }

        else
        {
            saveRules = [];
            formatOnSave = false;
        }

        var problemRules = NormalizeCodeStyleRuleList(rawAuto.ProblemRules);

        return new CodeStyleAutoStyleSettings
        {
            FormatOnSave = formatOnSave,
            OnLineCommit = rawAuto.OnLineCommit,
            OnQuickFix = rawAuto.OnQuickFix,
            LineCommitRules = commitRules,
            SaveRules = saveRules,
            ProblemRules = problemRules
        };
    }

    private static CodeStyleCustomPreset? NormalizeCustomCodeStylePreset(CodeStyleCustomPreset raw)
    {
        var name = SanitizeCustomPresetName(raw.Name);

        if (name.Length == 0)
        {
            return null;
        }

        var basePreset = NormalizeCodeStyleBasePreset(raw.Base);
        var indentWidth = raw.IndentWidth <= 0 ? 4 : Math.Clamp(raw.IndentWidth, 1, 16);
        var indentStyle = string.Equals(raw.IndentStyle?.Trim(), "tab", StringComparison.OrdinalIgnoreCase)
            ? "tab"
            : "space";
        var tabWidth = raw.TabWidth <= 0 ? indentWidth : Math.Clamp(raw.TabWidth, 1, 16);

        return new CodeStyleCustomPreset
        {
            Name = name,
            Base = basePreset,
            IndentWidth = indentWidth,
            IndentStyle = indentStyle,
            TabWidth = tabWidth,
            LineEnding = NormalizeCodeStyleLineEnding(raw.LineEnding, basePreset),
            Hosts = NormalizeCodeStyleHosts(raw.Hosts, basePreset),
            Rules = NormalizeCodeStyleRules(raw.Rules),
            AutoStyle = NormalizeCodeStyleAutoStyle(raw.AutoStyle)
        };
    }

    private static string SanitizeCustomPresetName(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return string.Empty;
        }

        var chars = new List<char>(Math.Min(raw.Length, 60));

        foreach (var ch in raw)
        {
            if (char.IsControl(ch))
            {
                continue;
            }

            chars.Add(ch);

            if (chars.Count >= 60)
            {
                break;
            }
        }

        return new string([.. chars]).Trim();
    }

    private static string? NormalizeCodeStyleSlug(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var trimmed = raw
            .Trim()
            .ToLowerInvariant();

        if (trimmed.Length == 0 || trimmed.Length > 48)
        {
            return null;
        }

        foreach (var ch in trimmed)
        {
            if (!((ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '-'))
            {
                return null;
            }
        }

        return trimmed;
    }

    /// <summary>
    /// Detects a persisted v1 <c>codeStyle</c> object (missing or older <c>schemaVersion</c>) and
    /// builds a JSON baseline identical to <paramref name="migrated"/> except with its raw
    /// <c>codeStyle</c> element restored, so <see cref="UserStateStore.ApplyChanges"/> diffs and
    /// persists only the one-time schema upgrade under the cross-process lock (#673).
    /// </summary>
    public static bool TryBuildPreMigrationBaseline(string? rawJson, ProductSettings migrated, out string baselineJson)
    {
        baselineJson = string.Empty;

        if (string.IsNullOrWhiteSpace(rawJson) || migrated.CodeStyle is null)
        {
            return false;
        }

        try
        {
            using var rawDoc = JsonDocument.Parse(rawJson);

            if (
                rawDoc.RootElement.ValueKind != JsonValueKind.Object
                || !rawDoc.RootElement.TryGetProperty("codeStyle", out var rawCodeStyle)
                || rawCodeStyle.ValueKind != JsonValueKind.Object
            )
            {
                return false;
            }

            if (
                rawCodeStyle.TryGetProperty("schemaVersion", out var verEl)
                && verEl.ValueKind == JsonValueKind.Number
                && verEl.TryGetInt32(out var ver)
                && ver >= CurrentCodeStyleSchemaVersion
            )
            {
                return false;
            }

            using var migratedDoc = JsonDocument.Parse(migrated.ToJson());
            using var stream = new MemoryStream();

            using (var writer = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = true }))
            {
                writer.WriteStartObject();

                foreach (var prop in migratedDoc.RootElement.EnumerateObject())
                {
                    writer.WritePropertyName(prop.Name);

                    if (string.Equals(prop.Name, "codeStyle", StringComparison.Ordinal))
                    {
                        rawCodeStyle.WriteTo(writer);
                    }

                    else
                    {
                        prop.Value.WriteTo(writer);
                    }
                }

                writer.WriteEndObject();
            }

            baselineJson = Encoding.UTF8.GetString(stream.ToArray());
            return true;
        }

        catch (JsonException)
        {
            return false;
        }
    }

    /// <summary>
    /// Materializes a baseline <see cref="CodeStyleSettings"/> preserving legacy
    /// <see cref="FormatIndentSize"/> and <see cref="AutoAlignAsKeywords"/> values when a partial
    /// update initializes <see cref="CodeStyle"/> from null (#570).
    /// </summary>
    public static CodeStyleSettings CreateMigratedCodeStyle(int formatIndentSize, bool autoAlignAsKeywords)
    {
        var width = Math.Clamp(formatIndentSize, 1, 16);
        var baseline = new CodeStyleSettings
        {
            SchemaVersion = CurrentCodeStyleSchemaVersion,
            IndentWidth = width,
            TabWidth = width,
            LineEnding = "auto",
            Hosts = ["excel"],
            AutoStyle = new CodeStyleAutoStyleSettings
            {
                FormatOnSave = false,
                OnLineCommit = true,
                OnQuickFix = false,
                LineCommitRules = [.. DefaultCodeStyleLineCommitRules],
                SaveRules = [],
                ProblemRules = []
            }
        };
        return autoAlignAsKeywords ? ApplyLegacyAutoAlign(baseline, width, true) : baseline;
    }

    /// <summary>
    /// Synchronizes an existing <see cref="CodeStyleSettings"/> instance with a legacy
    /// <see cref="AutoAlignAsKeywords"/> toggle so API/script updates stay consistent (#570).
    /// </summary>
    public static CodeStyleSettings ApplyLegacyAutoAlign(
        CodeStyleSettings current,
        int formatIndentSize,
        bool autoAlignAsKeywords
    )
    {
        var rules = current.Rules is not null
            ? new Dictionary<string, CodeStyleRuleOverride>(current.Rules, StringComparer.Ordinal)
            : new Dictionary<string, CodeStyleRuleOverride>(StringComparer.Ordinal);
        var auto = current.AutoStyle ?? new CodeStyleAutoStyleSettings();
        List<string> commitRules = auto.LineCommitRules is not null
            ? [.. auto.LineCommitRules]
            : [.. DefaultCodeStyleLineCommitRules];

        if (autoAlignAsKeywords)
        {
            if (!rules.TryGetValue("align-declarations", out var existing))
            {
                using var colDoc = JsonDocument.Parse("\"column\"");
                rules["align-declarations"] = new CodeStyleRuleOverride
                {
                    Enabled = true,
                    Options = new Dictionary<string, JsonElement>(StringComparer.Ordinal)
                    {
                        ["style"] = colDoc.RootElement.Clone()
                    }
                };
            }

            else
            {
                rules["align-declarations"] = existing with { Enabled = true };
            }

            if (!commitRules.Contains("align-declarations", StringComparer.Ordinal))
            {
                commitRules.Add("align-declarations");
                commitRules.Sort(StringComparer.Ordinal);
            }
        }

        else
        {
            commitRules.RemoveAll(code => string.Equals(code, "align-declarations", StringComparison.Ordinal));

            if (rules.TryGetValue("align-declarations", out var existing))
            {
                rules["align-declarations"] = existing with { Enabled = false };
            }

            else
            {
                rules["align-declarations"] = new CodeStyleRuleOverride { Enabled = false };
            }
        }

        return current with
        {
            IndentWidth = current.IndentWidth > 0 ? current.IndentWidth : Math.Clamp(formatIndentSize, 1, 16),
            Rules = rules.Count > 0 ? rules : null,
            AutoStyle = auto with
            {
                OnQuickFix = autoAlignAsKeywords,
                LineCommitRules = commitRules
            }
        };
    }

    /// <summary>
    /// Returns true when <paramref name="codeStyle"/> has declaration alignment active on Quick Fix
    /// or line commit, keeping the legacy <see cref="AutoAlignAsKeywords"/> flag in sync (#570).
    /// </summary>
    public static bool IsLegacyAutoAlignActive(CodeStyleSettings? codeStyle)
    {
        if (codeStyle is null || !codeStyle.Enabled)
        {
            return false;
        }

        var basePreset = codeStyle.Preset;

        if (
            basePreset.StartsWith(CustomCodeStylePresetPrefix, StringComparison.Ordinal)
            && codeStyle.CustomPresets is not null
                && codeStyle.CustomPresets.TryGetValue(basePreset[CustomCodeStylePresetPrefix.Length..], out var custom)
        )
        {
            basePreset = custom.Base;
        }

        var alignEnabled = codeStyle.Rules is not null && codeStyle.Rules.TryGetValue("align-declarations", out var ov)
            ? ov.Enabled
            : string.Equals(basePreset, "full", StringComparison.OrdinalIgnoreCase);

        if (!alignEnabled)
        {
            return false;
        }

        var auto = codeStyle.AutoStyle;
        return auto is not null
            && (auto.OnQuickFix
                || (auto.OnLineCommit
                    && auto.LineCommitRules is not null
                        && auto.LineCommitRules.Contains("align-declarations", StringComparer.Ordinal)));
    }

    /// <summary>
    /// Derives the three editor settings owned by promoted Code Style rules
    /// (<c>option-explicit</c>, <c>declaration-placement</c>, <c>next-variable</c>) so host
    /// updates stay synchronized with the UI's <c>deriveRuleSyncedSettings</c> (#570).
    /// </summary>
    public static (
        bool InsertOptionExplicit,
        string DeclareVariablePosition,
        bool SmartEnterOmitNextVariable
    ) DeriveRuleSyncedSettings(CodeStyleSettings codeStyle)
    {
        ArgumentNullException.ThrowIfNull(codeStyle);

        if (!codeStyle.Enabled)
        {
            return (false, "top", false);
        }

        var basePreset = codeStyle.Preset;
        CodeStyleCustomPreset? custom = null;

        if (
            basePreset.StartsWith(CustomCodeStylePresetPrefix, StringComparison.Ordinal)
            && codeStyle.CustomPresets is not null
                && codeStyle.CustomPresets.TryGetValue(basePreset[CustomCodeStylePresetPrefix.Length..], out custom)
        )
        {
            basePreset = custom.Base;
        }

        if (string.Equals(basePreset, "author", StringComparison.OrdinalIgnoreCase))
        {
            basePreset = "full";
        }

        CodeStyleRuleOverride? EffectiveOverride(string code)
        {
            if (codeStyle.Rules is not null && codeStyle.Rules.TryGetValue(code, out var ov))
            {
                return ov;
            }

            if (custom?.Rules is not null && custom.Rules.TryGetValue(code, out var customOv))
            {
                return customOv;
            }

            return null;
        }

        var isFull = string.Equals(basePreset, "full", StringComparison.OrdinalIgnoreCase);
        var isMinimal = string.Equals(basePreset, "minimal", StringComparison.OrdinalIgnoreCase);

        var optExpOv = EffectiveOverride("option-explicit");
        var insertOptionExplicit = optExpOv is not null ? optExpOv.Enabled : !isMinimal;

        var declOv = EffectiveOverride("declaration-placement");
        var declEnabled = declOv is not null ? declOv.Enabled : !isMinimal;
        var rawPos = declEnabled && declOv?.Options is not null
            && declOv.Options.TryGetValue("position", out var posEl)
            && posEl.ValueKind == JsonValueKind.String
            ? posEl.GetString()
            : null;
        var declareVariablePosition = string.Equals(rawPos, "aboveUsage", StringComparison.Ordinal)
            ? "aboveUsage"
            : "top";

        var nextOv = EffectiveOverride("next-variable");
        var nextEnabled = nextOv is not null ? nextOv.Enabled : isFull;
        var nextStyle = nextOv?.Options is not null
            && nextOv.Options.TryGetValue("style", out var styleEl)
            && styleEl.ValueKind == JsonValueKind.String
            ? styleEl.GetString()
            : "omit";
        var smartEnterOmitNextVariable = nextEnabled
            && !string.Equals(nextStyle, "explicit", StringComparison.OrdinalIgnoreCase);

        return (insertOptionExplicit, declareVariablePosition, smartEnterOmitNextVariable);
    }

    private static bool IsAllowedCodeStyleOptionValue(JsonElement value)
    {
        switch (value.ValueKind)
        {
            case JsonValueKind.True:
            case JsonValueKind.False:
            case JsonValueKind.Number:
                return true;

            case JsonValueKind.String:
                return (value.GetString()?.Length ?? 0) <= 256;

            case JsonValueKind.Array:
                {
                    var count = 0;

                    foreach (var item in value.EnumerateArray())
                    {
                        count++;

                        if (count > 128 || item.ValueKind != JsonValueKind.String)
                        {
                            return false;
                        }

                        if ((item.GetString()?.Length ?? 0) > 128)
                        {
                            return false;
                        }
                    }

                    return true;
                }

            default:
                return false;
        }
    }

    private static string FileNameOf(string path)
    {
        var slash = path.LastIndexOf('\\');
        return slash >= 0 && slash + 1 < path.Length ? path[(slash + 1)..] : path;
    }
}

/// <summary>Selective auto-styling triggers persisted inside <see cref="CodeStyleSettings"/> (#570, #673).</summary>
public sealed record CodeStyleAutoStyleSettings
{
    [JsonPropertyName("formatOnSave")]
    public bool FormatOnSave { get; set; }
    [JsonPropertyName("onLineCommit")]
    public bool OnLineCommit { get; set; } = true;
    [JsonPropertyName("onQuickFix")]
    public bool OnQuickFix { get; set; }
    [JsonPropertyName("lineCommitRules")]
    public List<string>? LineCommitRules { get; set; }
    [JsonPropertyName("saveRules")]
    public List<string>? SaveRules { get; set; }
    [JsonPropertyName("problemRules")]
    public List<string>? ProblemRules { get; set; }
}

/// <summary>Per-rule enablement and option overrides inside <see cref="CodeStyleSettings"/> (#570).</summary>
public sealed record CodeStyleRuleOverride
{
    [JsonPropertyName("enabled")]
    public bool Enabled { get; set; } = true;
    [JsonPropertyName("options")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Dictionary<string, JsonElement>? Options { get; set; }
}

/// <summary>A user-saved custom Code Style preset persisted inside <see cref="CodeStyleSettings"/> (#570).</summary>
public sealed record CodeStyleCustomPreset
{
    [JsonPropertyName("name")]
    public string Name { get; set; } = string.Empty;
    [JsonPropertyName("base")]
    public string Base { get; set; } = "default";
    [JsonPropertyName("indentWidth")]
    public int IndentWidth { get; set; } = 4;
    [JsonPropertyName("indentStyle")]
    public string IndentStyle { get; set; } = "space";
    [JsonPropertyName("tabWidth")]
    public int TabWidth { get; set; } = 4;
    [JsonPropertyName("lineEnding")]
    public string? LineEnding { get; set; }
    [JsonPropertyName("hosts")]
    public List<string>? Hosts { get; set; }
    [JsonPropertyName("rules")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Dictionary<string, CodeStyleRuleOverride>? Rules { get; set; }
    [JsonPropertyName("autoStyle")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public CodeStyleAutoStyleSettings? AutoStyle { get; set; }
}

/// <summary>VBA Code Style preset, global options, rule overrides, custom presets, and auto-style settings (#570, #673).</summary>
public sealed record CodeStyleSettings
{
    [JsonPropertyName("schemaVersion")]
    public int SchemaVersion { get; set; }
    [JsonPropertyName("enabled")]
    public bool Enabled { get; set; } = true;
    [JsonPropertyName("preset")]
    public string Preset { get; set; } = "default";
    [JsonPropertyName("indentWidth")]
    public int IndentWidth { get; set; } = 4;
    [JsonPropertyName("indentStyle")]
    public string IndentStyle { get; set; } = "space";
    [JsonPropertyName("tabWidth")]
    public int TabWidth { get; set; } = 4;
    [JsonPropertyName("lineEnding")]
    public string? LineEnding { get; set; }
    [JsonPropertyName("hosts")]
    public List<string>? Hosts { get; set; }
    [JsonPropertyName("rules")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Dictionary<string, CodeStyleRuleOverride>? Rules { get; set; }
    [JsonPropertyName("autoStyle")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public CodeStyleAutoStyleSettings? AutoStyle { get; set; }
    [JsonPropertyName("customPresets")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public Dictionary<string, CodeStyleCustomPreset>? CustomPresets { get; set; }
}

/// <summary>Per-token foreground color and font-style overrides inside a custom theme (#473).</summary>
public sealed record CustomTokenStyle
{
    [JsonPropertyName("color")]
    public string Color { get; set; } = string.Empty;
    [JsonPropertyName("bold")]
    public bool Bold { get; set; }
    [JsonPropertyName("italic")]
    public bool Italic { get; set; }
}

/// <summary>A user-defined custom color theme persisted in settings.json (#473).</summary>
public sealed record CustomThemeDefinition
{
    [JsonPropertyName("name")]
    public string Name { get; set; } = string.Empty;
    [JsonPropertyName("base")]
    public string Base { get; set; } = "dark";
    [JsonPropertyName("highContrast")]
    public bool HighContrast { get; set; }
    [JsonPropertyName("accent")]
    public string Accent { get; set; } = string.Empty;
    [JsonPropertyName("tokens")]
    public Dictionary<string, CustomTokenStyle>? Tokens { get; set; }
    [JsonPropertyName("colors")]
    public Dictionary<string, string>? Colors { get; set; }
}

[JsonSourceGenerationOptions(WriteIndented = true)]
[JsonSerializable(typeof(ProductSettings))]
[JsonSerializable(typeof(Dictionary<string, CustomThemeDefinition>))]
[JsonSerializable(typeof(CodeStyleSettings))]
[JsonSerializable(typeof(CodeStyleRuleOverride))]
[JsonSerializable(typeof(CodeStyleAutoStyleSettings))]
[JsonSerializable(typeof(CodeStyleCustomPreset))]
[JsonSerializable(typeof(Dictionary<string, CodeStyleCustomPreset>))]
public sealed partial class ProductSettingsContext : JsonSerializerContext;
