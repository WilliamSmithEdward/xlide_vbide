using System.Text.Json.Serialization;
using Xlide.Vbe.Core.Editor;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Tells the surface a module is open and what its text is. The page keeps a live model per
/// open module (decision 12); the project is the workbook display name that, with the module
/// name, is the document's identity. Idempotent on the page: a model that already exists
/// adopts the text instead of being replaced.
/// </summary>
public sealed record OpenDocumentMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("seq")] int Seq
);

/// <summary>
/// A form's design, answering the page's requestFormMarkup: the markup TEXT and the walked
/// SPEC it was printed from, in one message so the designer tab's two halves - the document
/// and the visual - are the same walk and cannot skew. `markup` null means the form could not
/// be projected and `reason` says why - the tab shows the reason rather than an empty
/// document pretending to be a form.
/// </summary>
public sealed record FormMarkupMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("markup")] string? Markup,
    [property: JsonPropertyName("reason")] string? Reason,
    [property: JsonPropertyName("form")] FormMarkupBox? Form = null,
    [property: JsonPropertyName("controls")] FormMarkupControl[]? Controls = null
);

/// <summary>
/// How an apply of the markup tab's document ended: what landed, and why it stopped if it
/// did. A fresh formMarkup follows it either way, because what LANDED is on the form even
/// when the apply stopped partway - the tab shows the truth, the refusal explains the gap.
/// </summary>
public sealed record FormMarkupAppliedMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("added")] string[] Added,
    [property: JsonPropertyName("removed")] string[] Removed,
    [property: JsonPropertyName("set")] int Set,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The lint of a markup document, answering the page's lintFormMarkup: every finding the
/// tolerant parse collects, where the strict apply stops at the first. Pure text both ways -
/// no designer is touched, so no window can stir.
/// </summary>
public sealed record FormMarkupLintMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("findings")] FormMarkupLintFinding[] Findings,
    // The DRAFT the text describes, when it parses strictly: the same ride the squiggles
    // take, so the canvas can follow the document as it is typed without a second parser
    // or a second round trip - and without the form being touched. Dialect fields only;
    // the page carries display extras over from the last applied projection by name.
    [property: JsonPropertyName("draftForm")] FormMarkupBox? DraftForm = null,
    [property: JsonPropertyName("draft")] FormMarkupControl[]? Draft = null
);

/// <summary>
/// The host's Ctrl+S with a designer tab active: the page applies the tab's document to
/// the form and calls back for the raw save ("saveOnly"). The document lives in the page,
/// so the host cannot flush it itself the way it flushes code edits before a save.
///
/// `Run` is the same handshake asked for by F5, and the callback it comes back through is
/// "runOnly" - the launch with no save, because the native editor never saves on Run and the
/// guarantee F5 needs, that the window which opens is the document, is the apply itself. The
/// intent travels WITH the request rather than being remembered here, because a refused apply
/// calls nothing back at all: a flag waiting on the host for a callback that never comes
/// would fire on somebody else's Ctrl+S minutes later.
/// </summary>
public sealed record DesignerApplySaveMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("run")] bool Run = false
);

/// <summary>
/// The markup language's whole vocabulary, answering the page's requestFormMarkupVocabulary:
/// every kind a document can spell and every property each kind holds, with what it takes, what
/// it holds untouched, and what its type library says about it.
///
/// MEASURED, never written down: each kind's is read from a bare instance of its coclass and its
/// own ITypeInfo (ControlDefaults), so the completions offer what MSForms on THIS machine has
/// rather than what a table of ours remembers. Sent once per session - a registered coclass does
/// not change while Excel is up - and the page's providers answer from it without a round trip.
/// </summary>
public sealed record FormMarkupVocabularyMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("kinds")] FormMarkupKind[] Kinds
);

/// <summary>One kind a document can name: its ProgID, whether it holds children, and its
/// properties. `Form` is here too, described from the live form rather than from a coclass,
/// because a document always has exactly one and its lines are the first a developer types.</summary>
public sealed record FormMarkupKind(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("progId")] string? ProgId,
    [property: JsonPropertyName("container")] bool Container,
    [property: JsonPropertyName("properties")] FormMarkupProperty[] Properties,
    /// <summary>What the kind IS, in a line - the sentence a hover leads with. The wording is
    /// this product's, because MSForms ships no help strings to read it out of.</summary>
    [property: JsonPropertyName("doc")] string? Doc = null
);

/// <summary>One property line a document may carry: the path, the type it is declared as, the
/// value an untouched control holds, the library's own sentence about it, and its enum's members
/// where it has them. A colour says so, because the dialect spells one as &amp;Hbbggrr&amp;.</summary>
public sealed record FormMarkupProperty(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("type")] string? Type,
    [property: JsonPropertyName("default")] string? Default,
    [property: JsonPropertyName("doc")] string? Doc,
    [property: JsonPropertyName("members")] FormMarkupEnumMember[]? Members,
    [property: JsonPropertyName("colour")] bool Colour,
    /// <summary>Values that are not an enum's members but are still worth offering, because the
    /// machine can be asked what they are: a font's faces, today, which is the whole list. The
    /// property still takes anything - MSForms stores a face as a plain string.</summary>
    [property: JsonPropertyName("values")] string[]? Values = null
);

/// <summary>One member of a property's enum: the name the developer writes, and the number
/// behind it - both, because the dialect takes either.</summary>
public sealed record FormMarkupEnumMember(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("value")] int Value
);

/// <summary>One squiggle: 1-based line, the reason, and "error" or "warning".</summary>
public sealed record FormMarkupLintFinding(
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("message")] string Message,
    [property: JsonPropertyName("severity")] string Severity
);

/// <summary>The form's own box, as the markup layer projects it: points, like every bound.
/// Colours arrive as CSS, converted host-side through the system palette, so the canvas
/// paints what this machine's real form surface would; insides are the designer's own
/// client area, the parity numbers the canvas derives its chrome from.</summary>
public sealed record FormMarkupBox(
    [property: JsonPropertyName("caption")] string? Caption,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height,
    [property: JsonPropertyName("backColor")] string? BackColor = null,
    [property: JsonPropertyName("foreColor")] string? ForeColor = null,
    [property: JsonPropertyName("insideWidth")] double? InsideWidth = null,
    [property: JsonPropertyName("insideHeight")] double? InsideHeight = null,
    [property: JsonPropertyName("picture")] FormMarkupPicture? Picture = null,
    [property: JsonPropertyName("buttonFace")] string? ButtonFace = null
);

/// <summary>
/// A picture and how it sits, for the canvas to paint. Display truth of the purest kind: the
/// dialect cannot speak a picture - it is binary in the form's .frx, and MSForms does not
/// remember the file it came from - so it rides the projection or it is not drawn at all.
///
/// The two placements are the two families MSForms has, and a control has one or the other. A
/// SURFACE picture (the form, an Image, a Frame, a Page) is placed by size mode, alignment and
/// tiling; a CAPTION picture (a button, a Label, a check box) by its position around the caption.
/// </summary>
public sealed record FormMarkupPicture(
    [property: JsonPropertyName("src")] string Source,
    [property: JsonPropertyName("sizeMode")] int? SizeMode = null,
    [property: JsonPropertyName("alignment")] int? Alignment = null,
    [property: JsonPropertyName("tiling")] bool? Tiling = null,
    [property: JsonPropertyName("position")] int? Position = null
);

/// <summary>
/// One control of the projection, flat with a parent NAME - the walk's own shape. Bounds are
/// points relative to the parent's client area, which is MSForms' own coordinate model; the
/// canvas composes them by nesting rather than by arithmetic. The display fields beyond the
/// markup's vocabulary - font, colours, a container's real client area - ride here for the
/// canvas's parity with the real form surface; the DOCUMENT deliberately does not speak them.
/// </summary>
public sealed record FormMarkupControl(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("caption")] string? Caption,
    [property: JsonPropertyName("left")] double? Left,
    [property: JsonPropertyName("top")] double? Top,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height,
    [property: JsonPropertyName("parent")] string? Parent,
    [property: JsonPropertyName("fontName")] string? FontName = null,
    [property: JsonPropertyName("fontSize")] double? FontSize = null,
    [property: JsonPropertyName("fontBold")] bool? FontBold = null,
    [property: JsonPropertyName("fontItalic")] bool? FontItalic = null,
    [property: JsonPropertyName("backColor")] string? BackColor = null,
    [property: JsonPropertyName("foreColor")] string? ForeColor = null,
    [property: JsonPropertyName("insideWidth")] double? InsideWidth = null,
    [property: JsonPropertyName("insideHeight")] double? InsideHeight = null,
    [property: JsonPropertyName("tabs")] string[]? Tabs = null,
    /// <summary>Where the control sits in its container's TAB ORDER. Display truth, like the
    /// fonts and the client areas beside it: the dialect does not print a tab index, and the
    /// tab-order dialog reads it from the projection rather than walking the form again.</summary>
    [property: JsonPropertyName("tabIndex")] int? TabIndex = null,
    [property: JsonPropertyName("picture")] FormMarkupPicture? Picture = null,
    [property: JsonPropertyName("tabStop")] bool? TabStop = null,
    [property: JsonPropertyName("backStyle")] int? BackStyle = null,
    [property: JsonPropertyName("borderStyle")] int? BorderStyle = null,
    [property: JsonPropertyName("borderColor")] string? BorderColor = null,
    [property: JsonPropertyName("specialEffect")] int? SpecialEffect = null,
    [property: JsonPropertyName("textAlign")] int? TextAlign = null,
    [property: JsonPropertyName("alignment")] int? Alignment = null,
    [property: JsonPropertyName("checked")] bool? Checked = null,
    [property: JsonPropertyName("enabled")] bool? Enabled = null,
    [property: JsonPropertyName("wordWrap")] bool? WordWrap = null,
    [property: JsonPropertyName("text")] string? Text = null,
    [property: JsonPropertyName("passwordChar")] string? PasswordChar = null,
    [property: JsonPropertyName("multiLine")] bool? MultiLine = null,
    [property: JsonPropertyName("tabStyle")] int? TabStyle = null,
    [property: JsonPropertyName("tabOrientation")] int? TabOrientation = null,
    [property: JsonPropertyName("fontUnderline")] bool? FontUnderline = null,
    [property: JsonPropertyName("fontStrikethrough")] bool? FontStrikethrough = null,
    [property: JsonPropertyName("orientation")] int? Orientation = null,
    [property: JsonPropertyName("showDropButtonWhen")] int? ShowDropButtonWhen = null,
    [property: JsonPropertyName("multiRow")] bool? MultiRow = null,
    [property: JsonPropertyName("accelerator")] string? Accelerator = null
);

/// <summary>
/// Tells the surface there is nothing to show: every pane is closed. The surface drops every
/// model and stays on screen with its empty workspace rather than yielding the frame back to
/// the native editor.
/// </summary>
public sealed record ClearDocumentMessage([property: JsonPropertyName("type")] string Type);

/// <summary>
/// Re-keys an open project's tabs, Monaco models, breakpoints, and bookmarks in place when an
/// unsaved workbook (<c>Book1</c>) is saved under a new file name (<c>Save As</c>) (#658).
/// </summary>
public sealed record RenameProjectMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("oldProject")] string OldProject,
    [property: JsonPropertyName("newProject")] string NewProject
);

/// <summary>One squiggle. Positions are one-based lines and columns, as the surface expects.</summary>
public sealed record EditorMarker(
    [property: JsonPropertyName("startLine")] int StartLine,
    [property: JsonPropertyName("startColumn")] int StartColumn,
    [property: JsonPropertyName("endLine")] int EndLine,
    [property: JsonPropertyName("endColumn")] int EndColumn,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("message")] string Message,
    [property: JsonPropertyName("code")] string? Code,
    /// <summary>
    /// `unnecessary` where the range is code the module does not need. The page fades it rather
    /// than underlining it; everything else leaves this null.
    /// </summary>
    [property: JsonPropertyName("tag")] string? Tag = null
);

/// <summary>Replaces every squiggle shown on one open module's model.</summary>
public sealed record SetDiagnosticsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("markers")] EditorMarker[] Markers
);

/// <summary>Scrolls a line into view without moving the caret.</summary>
public sealed record RevealLineMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("line")] int Line
);

/// <summary>
/// Puts the caret somewhere and reveals it. Distinct from revealLine, which only scrolls:
/// the caret decides what the editor's own commands act on, and the host syncs it into the
/// native pane before every one of them, so nothing that wants to run a particular procedure
/// can get there by scrolling alone.
/// </summary>
public sealed record SetCaretMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    // The end of a SELECTION, when the caret is meant to land on a span rather than a point: the
    // token a compile error named, selected the way the native editor selects it. Absent for a
    // plain caret, so the page's reading of the message is unchanged.
    [property: JsonPropertyName("endLine"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? EndLine = null,
    [property: JsonPropertyName("endColumn"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? EndColumn = null,
    // The module the caret belongs to, by name and workbook display name. Named, the page waits
    // for that module to be the one showing rather than placing the caret in whichever editor is
    // active when the message lands.
    [property: JsonPropertyName("module"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Module = null,
    [property: JsonPropertyName("project"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Project = null,
    [property: JsonPropertyName("preserveFocus"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] bool? PreserveFocus = null
);

/// <summary>
/// The modules the editor has open, and which one is showing. Projects runs parallel to
/// Modules - the workbook each tab belongs to, by the name the tree uses - so the strip can
/// say WHICH Module1 when two workbooks hold one. Faces runs parallel too: null or "code" is
/// a code pane mirrored from the host's own pane list, "design" is a form's designer tab,
/// which is THIS product's state rather than a mirror - the native designer window stays
/// down on purpose (the Toolbox trap), so these tabs exist only here and in the page.
///
/// Revision numbers the lists in the order they were sent, so a page activation made in
/// answer to one of them can say which (see EditorSurface's activateModule).
/// </summary>
public sealed record SetModulesMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("modules")] string[] Modules,
    [property: JsonPropertyName("projects")] string?[] Projects,
    [property: JsonPropertyName("active")] string? Active,
    [property: JsonPropertyName("activeProject")] string? ActiveProject,
    [property: JsonPropertyName("dirty")] bool[]? Dirty = null,
    [property: JsonPropertyName("faces")] string?[]? Faces = null,
    [property: JsonPropertyName("activeFace")] string? ActiveFace = null,
    [property: JsonPropertyName("revision")] long Revision = 0
);

/// <summary>The developer's settings, for the page's dialog and its typing behaviour.</summary>
public sealed record SetSettingsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("blockLayout")] string BlockLayout,
    [property: JsonPropertyName("continueCommentOnNewline")] bool ContinueCommentOnNewline,
    [property: JsonPropertyName("mirrorCommentSpacing")] bool MirrorCommentSpacing,
    [property: JsonPropertyName("insertOptionExplicit")] bool InsertOptionExplicit,
    [property: JsonPropertyName("treeFollowsEditor")] bool TreeFollowsEditor,
    [property: JsonPropertyName("formatIndentSize")] int FormatIndentSize,
    [property: JsonPropertyName("syncEngine")] string SyncEngine,
    [property: JsonPropertyName("designerSnap")] string DesignerSnap,
    [property: JsonPropertyName("designerGridSize")] int DesignerGridSize,
    /// <summary>Which explorer layout is showing: "tree" or "folders".</summary>
    [property: JsonPropertyName("explorerView")] string ExplorerView = "tree",
    /// <summary>Whether a save first writes every module's attribute annotations into its attributes.</summary>
    [property: JsonPropertyName("applyAttributesOnSave")] bool ApplyAttributesOnSave = true,
    /// <summary>How an unfolded module lists its members: "code", "name" or "kind".</summary>
    [property: JsonPropertyName("explorerSort")] string ExplorerSort = "code",
    /// <summary>The editor's colours: "system", "light" or "dark".</summary>
    [property: JsonPropertyName("theme")] string Theme = "system",
    /// <summary>Whether the editor asks GitHub for the newest release when it opens.</summary>
    [property: JsonPropertyName("updateCheckOnStart")] bool UpdateCheckOnStart = true,
    /// <summary>Whether lenses are drawn above procedures.</summary>
    [property: JsonPropertyName("codeLens")] bool CodeLens = true,
    /// <summary>Whether the code editors take Vim's modes and keys.</summary>
    [property: JsonPropertyName("vimMode")] bool VimMode = false,
    /// <summary>The size of the code text, as a percentage.</summary>
    [property: JsonPropertyName("editorZoom")] int EditorZoom = 100,
    /// <summary>The size of the text outside the code, in pixels.</summary>
    [property: JsonPropertyName("uiFontSize")] int UiFontSize = 12,
    /// <summary>Separate font size for bottom tool panes in pixels, or 0 to follow uiFontSize (#506).</summary>
    [property: JsonPropertyName("toolPaneFontSize")] int ToolPaneFontSize = 0,
    /// <summary>Whether the code editors show the minimap.</summary>
    [property: JsonPropertyName("minimap")] bool Minimap = true,
    /// <summary>Projects ignored by linting, Problems, and Tests (#344).</summary>
    [property: JsonPropertyName("ignoredProjects")] string[]? IgnoredProjects = null,
    /// <summary>Whether the Outline pane auto-expands the active member on cursor follow.</summary>
    [property: JsonPropertyName("outlineAutoExpand")] bool OutlineAutoExpand = true,
    /// <summary>Explicitly chosen UI/analyzer language code, or empty when unset.</summary>
    [property: JsonPropertyName("language")] string Language = "",
    /// <summary>Whether the startup language welcome popup has been dismissed.</summary>
    [property: JsonPropertyName("languageWelcomeDismissed")] bool LanguageWelcomeDismissed = false,
    /// <summary>Detected Office or Windows display language tag (BCP-47, e.g. "ja-JP").</summary>
    [property: JsonPropertyName("detectedLanguage")] string DetectedLanguage = "en-US",
    /// <summary>True under isolated automated harness runs unless explicitly testing the welcome popup.</summary>
    [property: JsonPropertyName("suppressLanguageWelcome")] bool SuppressLanguageWelcome = false,
    /// <summary>Configured monospace font family for code editors, or empty for default (#462).</summary>
    [property: JsonPropertyName("editorFontFamily")] string EditorFontFamily = "",
    /// <summary>Installed Windows TrueType/OpenType monospace font families for the font picker (#462).</summary>
    [property: JsonPropertyName("installedMonospaceFonts")] string[]? InstalledMonospaceFonts = null,
    /// <summary>Ordered command ids pinned to the custom toolbar tray (#463).</summary>
    [property: JsonPropertyName("toolbarPinnedCommands")] string[]? ToolbarPinnedCommands = null,
    /// <summary>Custom keyboard shortcut overrides keyed by command id (#477).</summary>
    [property: JsonPropertyName("editorKeybindings")] Dictionary<string, string>? EditorKeybindings = null,
    /// <summary>Editor indentation guide style: "solid", "dashed", "dotted", or "off" (#465).</summary>
    [property: JsonPropertyName("indentGuideStyle")] string IndentGuideStyle = "solid",
    /// <summary>Hides diagnostic problem count badges on Explorer rows (#470).</summary>
    [property: JsonPropertyName("explorerHideProblemBadges")] bool ExplorerHideProblemBadges = false,
    /// <summary>Pins PERSONAL.XLSB to the bottom of the Explorer tree (#470).</summary>
    [property: JsonPropertyName("explorerPinPersonalToBottom")] bool ExplorerPinPersonalToBottom = true,
    /// <summary>How PERSONAL.XLSB is shown: "noChange", "pinToBottom", or "hidden" (#514).</summary>
    [property: JsonPropertyName("explorerPersonalWorkbookMode")] string ExplorerPersonalWorkbookMode = "pinToBottom",
    /// <summary>Hides diagnostic problem count badges on editor tabs (#470).</summary>
    [property: JsonPropertyName("editorHideTabProblemBadges")] bool EditorHideTabProblemBadges = false,
    /// <summary>Enables native VBE-style single-buffer free-edit mode in the Immediate pane (#471).</summary>
    [property: JsonPropertyName("immediateFreeEditMode")] bool ImmediateFreeEditMode = false,
    /// <summary>Omits the loop variable name on Smart Enter `Next` closers (#472).</summary>
    [property: JsonPropertyName("smartEnterOmitNextVariable")] bool SmartEnterOmitNextVariable = false,
    /// <summary>Auto-inserts `On Error GoTo 0` after `On Error Resume Next` on Enter (#472).</summary>
    [property: JsonPropertyName("smartEnterAutoOnErrorGoto0")] bool SmartEnterAutoOnErrorGoto0 = false,
    /// <summary>Automatically aligns `As` keywords on line commit and Format Document (#468).</summary>
    [property: JsonPropertyName("autoAlignAsKeywords")] bool AutoAlignAsKeywords = false,
    /// <summary>Where the Declare variable quick fix inserts Dim: "top" or "aboveUsage" (#540).</summary>
    [property: JsonPropertyName("declareVariablePosition")] string DeclareVariablePosition = "top",
    /// <summary>User-defined custom color themes keyed by slug id (#473).</summary>
    [property: JsonPropertyName("customThemes")] Dictionary<string, CustomThemeDefinition>? CustomThemes = null,
    /// <summary>Tool pane ids whose tab count badges are hidden.</summary>
    [property: JsonPropertyName("hiddenPaneBadges")] string[]? HiddenPaneBadges = null,
    /// <summary>Explorer folder auto-collapse mode: "keepOpen", "onEditorFollow", or "always" (#562).</summary>
    [property: JsonPropertyName("explorerFolderAutoCollapse")] string ExplorerFolderAutoCollapse = "keepOpen",
    /// <summary>Explorer module auto-collapse mode: "always", "onEditorFollow", or "keepOpen" (#579).</summary>
    [property: JsonPropertyName("explorerModuleAutoCollapse")] string ExplorerModuleAutoCollapse = "always",
    /// <summary>Call Stack display mode: "current" or "fullChain" (#560).</summary>
    [property: JsonPropertyName("callStackMode")] string CallStackMode = "current",
    /// <summary>VBA Code Style configuration (presets, rule overrides, auto-style triggers) (#570).</summary>
    [property: JsonPropertyName("codeStyle")] CodeStyleSettings? CodeStyle = null,
    /// <summary>Whether the startup Code Style welcome popup has been dismissed.</summary>
    [property: JsonPropertyName("codeStyleWelcomeDismissed")] bool CodeStyleWelcomeDismissed = false,
    /// <summary>Whether clicking or selecting a word highlights other matching occurrences (#609).</summary>
    [property: JsonPropertyName("highlightOccurrences")] bool HighlightOccurrences = true,
    /// <summary>Word navigation style for Ctrl+Right / Left: "wordStart" (Windows / VBE) or "wordEnd" (VS Code) (#634).</summary>
    [property: JsonPropertyName("wordNavigation")] string WordNavigation = "wordStart",
    /// <summary>Mouse hover Quick Info popup mode: "always", "breakOnly", or "never" (#675).</summary>
    [property: JsonPropertyName("hoverPopup")] string HoverPopup = "always"
);

/// <summary>One frame in the Break-Mode Call Stack pane (#560).</summary>
public sealed record SurfaceCallStackFrame(
    [property: JsonPropertyName("index")] int Index,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("procedure")] string Procedure,
    [property: JsonPropertyName("line")] int? Line,
    [property: JsonPropertyName("raw")] string Raw,
    [property: JsonPropertyName("navigable")] bool IsNavigable
);

/// <summary>Host-pushed Break-Mode Call Stack snapshot (#560).</summary>
public sealed record SetCallStackMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("stopped")] bool Stopped,
    [property: JsonPropertyName("frames")] SurfaceCallStackFrame[] Frames,
    [property: JsonPropertyName("activeIndex")] int ActiveIndex,
    [property: JsonPropertyName("fullChain")] bool FullChain
);

/// <summary>One search hit, as the results list draws it. Project is the display name.</summary>
public sealed record SurfaceSearchMatch(
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("length")] int Length,
    [property: JsonPropertyName("preview")] string Preview
);

/// <summary>
/// A search's answer, echoing the id the page asked with. Invalid says the query was asked as
/// a pattern and is not one, which the widget says in place of "No matches".
/// </summary>
public sealed record SearchResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("matches")] SurfaceSearchMatch[] Matches,
    [property: JsonPropertyName("truncated")] bool Truncated,
    [property: JsonPropertyName("replaced")] int Replaced = 0,
    [property: JsonPropertyName("invalid")] bool Invalid = false,
    [property: JsonPropertyName("singleModule"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? SingleModule = null,
    [property: JsonPropertyName("singleProject"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? SingleProject = null
);

/// <summary>Identifies one specific search match coordinate for selective or single-match replacement (#644).</summary>
public readonly record struct SearchReplaceTarget(string? Project, string Module, int Line, int Column);

/// <summary>One row of the Watch panel: a watch expression and where it stands.</summary>
public sealed record SurfaceWatchRow(
    [property: JsonPropertyName("expression")] string Expression,
    [property: JsonPropertyName("value")] string Value,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("context")] string Context,
    [property: JsonPropertyName("depth")] int Depth = 0,
    [property: JsonPropertyName("expandable")] bool Expandable = false,
    [property: JsonPropertyName("expanded")] bool Expanded = false,
    [property: JsonPropertyName("nativeIndex")] int NativeIndex = -1
);

/// <summary>
/// One library the Object Browser lists: a referenced type library, or an open project -
/// the kind says which, because only a project's members can be navigated to.
/// </summary>
public sealed record ObLibraryRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("description")] string Description,
    [property: JsonPropertyName("kind")] string Kind
);

/// <summary>One browsable type of a library.</summary>
public sealed record ObTypeRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind
);

/// <summary>
/// One member of a type: its signature spelled the way VBA would. The line is where the
/// member lives in its module - meaningful only for project members, zero elsewhere.
/// </summary>
public sealed record ObMemberRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("signature")] string Signature,
    [property: JsonPropertyName("description")] string Description,
    [property: JsonPropertyName("line")] int Line
);

/// <summary>The referenced libraries, answering an Object Browser request.</summary>
public sealed record ObLibrariesResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("libraries")] ObLibraryRow[] Libraries
);

/// <summary>A library's types, answering an Object Browser request.</summary>
public sealed record ObTypesResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("types")] ObTypeRow[] Types
);

/// <summary>A type's members, answering an Object Browser request.</summary>
public sealed record ObMembersResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("members")] ObMemberRow[] Members
);

/// <summary>The Object Browser palette's theme and active UI language (#114, #438).</summary>
public sealed record SetThemeMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("light")] bool Light,
    [property: JsonPropertyName("theme")] string? Theme = null,
    [property: JsonPropertyName("language")] string Language = "en"
);

/// <summary>Which debug mode the editor is in: design, run, or break, plus ambient deferred-edit status (#607).</summary>
public sealed record SetDebugStateMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("mode")] string Mode,
    [property: JsonPropertyName("pendingEdits")] string? PendingEdits = null,
    [property: JsonPropertyName("blockingModule")] string? BlockingModule = null,
    [property: JsonPropertyName("blockingReason")] string? BlockingReason = null
);

/// <summary>The Watch panel's rows, replaced whole, with the active paused context when stopped (#636).</summary>
public sealed record SetWatchesMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("stopped")] bool Stopped,
    [property: JsonPropertyName("rows")] SurfaceWatchRow[] Rows,
    [property: JsonPropertyName("context")] string? Context = null
);

/// <summary>
/// A tab close the host is holding until the developer answers for the module's unsaved
/// changes. The page asks again with their choice.
/// </summary>
public sealed record ConfirmCloseMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("project")] string? Project
);

/// <summary>A code edit cannot be applied without ending the paused VBA run (#607).</summary>
public sealed record ConfirmBreakEditMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("reason")] string? Reason = null,
    [property: JsonPropertyName("followUp")] string? FollowUp = null,
    [property: JsonPropertyName("closeModule")] string? CloseModule = null,
    [property: JsonPropertyName("closeProject")] string? CloseProject = null
);

/// <summary>Shared per-user UI state for a fresh process's browser profile.</summary>
public sealed record SetUiStateMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("values")] Dictionary<string, string> Values,
    [property: JsonPropertyName("preferShared")] bool PreferShared
);

/// <summary>One row of the Locals panel: a variable in scope at the break.</summary>
public sealed record SurfaceLocalRow(
    [property: JsonPropertyName("expression")] string Expression,
    [property: JsonPropertyName("value")] string Value,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("depth")] int Depth = 0,
    [property: JsonPropertyName("expandable")] bool Expandable = false,
    [property: JsonPropertyName("expanded")] bool Expanded = false,
    [property: JsonPropertyName("nativeIndex")] int NativeIndex = -1
);

/// <summary>
/// What the debugger has in scope. Context names the broken procedure. Stopped false is the
/// idle state; stopped true with no rows is a break whose variables cannot be read yet, or a
/// scope with nothing in it - the panel must not claim "not stopped" during a break.
/// </summary>
public sealed record SetLocalsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("stopped")] bool Stopped,
    [property: JsonPropertyName("context")] string? Context,
    [property: JsonPropertyName("rows")] SurfaceLocalRow[] Rows
);

/// <summary>Outcome of an inline variable value edit in the Locals pane during Break Mode (#549).</summary>
public sealed record SetLocalValueResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("error"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Error = null
);

/// <summary>One finding as the surface's panel wants it.</summary>
public sealed record SurfaceFinding(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("code")] string? Code,
    [property: JsonPropertyName("message")] string Message,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("project")] string? Project = null
);

/// <summary>Everything the panel lists, for every module.</summary>
public sealed record SetFindingsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("findings")] SurfaceFinding[] Findings
);

/// <summary>
/// Current lifecycle status of the background analysis engine ("starting", "ready", "restarting",
/// or "unavailable"), so Problems, References, and navigation never masquerade an offline engine
/// as clean code (#567).
/// </summary>
public sealed record SetAnalysisStatusMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("status")] string Status,
    [property: JsonPropertyName("detail"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Detail = null
);

/// <summary>
/// One component in a project, with the kind the editor reports for it, and the folder its
/// <c>'@Folder("Parent.Child")</c> annotation names - null for a module that carries none, which
/// the folder view draws at the workbook's root.
/// </summary>
public sealed record SurfaceComponent(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] int Kind,
    [property: JsonPropertyName("folder")] string? Folder = null,
    // A worksheet's or chart's name on its tab, beside the code name as the native Project
    // Explorer shows it (#98). Null for every other module.
    [property: JsonPropertyName("caption"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Caption = null
);

/// <summary>One project and everything in it.</summary>
public sealed record SurfaceProject(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("components")] SurfaceComponent[] Components,
    [property: JsonPropertyName("locked")] bool Locked = false,
    [property: JsonPropertyName("ignored")] bool Ignored = false,
    [property: JsonPropertyName("startup")] bool Startup = false
);

/// <summary>
/// The whole project tree, for the explorer - and WHICH APPLICATION the tree belongs to, so the
/// page can shape what it offers: Access VBA has no UserForms, and a "New UserForm" item there
/// would promise what the host cannot do (the owner, 2026-08-19).
/// </summary>
public sealed record SetProjectsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("projects")] SurfaceProject[] Projects,
    [property: JsonPropertyName("host")] string Host
);

/// <summary>One test as the Tests pane draws it: identity, place, directive facts, and outcome.</summary>
public sealed record TestRowMessage(
    [property: JsonPropertyName("id")] string Id,
    /// <summary>
    /// The file the test lives in, as it is shown - a workbook in Excel, a document in Word.
    /// A module name is not an identity across files, so a row without this cannot be placed.
    /// </summary>
    [property: JsonPropertyName("file")] string File,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("procedure")] string Procedure,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("status")] string Status,
    [property: JsonPropertyName("message")] string? Message,
    [property: JsonPropertyName("durationMs")] double DurationMs,
    [property: JsonPropertyName("output")] string[] Output,
    [property: JsonPropertyName("tags")] string[] Tags,
    [property: JsonPropertyName("owner")] string? Owner,
    [property: JsonPropertyName("requirement")] string? Requirement,
    [property: JsonPropertyName("timeoutMs")] int? TimeoutMs,
    [property: JsonPropertyName("expectedError")] string? ExpectedError
);

/// <summary>
/// One open file's standing in the runner: what it is called, whether it carries a current
/// XlideAssert, and how many tests were discovered in it. The support module is installed per
/// file, because it is a module IN the file - so a session with two files open has two answers,
/// and a pane showing one number for both would be lying to whichever it did not mean.
/// </summary>
public sealed record TestFileMessage(
    [property: JsonPropertyName("file")] string File,
    [property: JsonPropertyName("support")] string Support,
    [property: JsonPropertyName("tests")] int Tests
);

/// <summary>
/// The Tests pane's whole picture in one message: every open file's support state, whether a run
/// is in flight and where it stands, and every known test with its latest outcome. Sent whole on
/// every change - discovery, run start, each landing result - because a panel diffing partial
/// updates is a panel that drifts.
/// </summary>
public sealed record SetTestsMessage(
    [property: JsonPropertyName("type")] string Type,
    /// <summary>
    /// The whole session's support standing, worst first: missing if any file holding tests has
    /// no XlideAssert, outdated if any is behind, installed when every file that needs one has a
    /// current one. `files` carries the per-file truth the summary is drawn from.
    /// </summary>
    [property: JsonPropertyName("support")] string Support,
    [property: JsonPropertyName("running")] bool Running,
    [property: JsonPropertyName("currentTest")] string? CurrentTest,
    /// <summary>When the last run finished, round-trip ISO 8601 with offset; null before any run.</summary>
    [property: JsonPropertyName("ranAt")] string? RanAt,
    [property: JsonPropertyName("files")] TestFileMessage[] Files,
    [property: JsonPropertyName("rows")] TestRowMessage[] Rows
);

/// <summary>
/// The module's text as the editor now holds it, to be adopted without disturbing the developer.
///
/// Distinct from loading a document: loading replaces the model and resets the undo stack and the
/// caret, which is right when the developer opens a different module and wrong when the text they
/// are in the middle of typing has merely been normalised underneath them.
/// </summary>
public sealed record SyncDocumentMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("seq")] int Seq
);

/// <summary>One line as the VBE stored it, with what the page should still hold there.</summary>
public sealed record AdoptedLine(
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("expected")] string Expected,
    [property: JsonPropertyName("text")] string Text
);

/// <summary>
/// The VBE's rewrite of lines it was just given - spacing, a closed string, `1#` for `1.0` - for
/// the page to show as the native editor does once a line is left. The page applies a line only
/// where it still reads what was written and the caret is not on it.
/// </summary>
public sealed record AdoptLinesMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("seq")] int Seq,
    [property: JsonPropertyName("lines")] AdoptedLine[] Lines
);

/// <summary>
/// Asks the page for a module's whole text, when the shadow here can no longer be trusted to
/// match it: an edit that arrived against text this side has since replaced, or a rebuild whose
/// length disagrees with the page's (#105). The page answers with documentText.
/// </summary>
public sealed record ResendDocumentMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project
);

/// <summary>Asks the surface to run one of the editor's own commands.</summary>
public sealed record EditorCommandMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] string Id
);

/// <summary>
/// Something the developer should be told, shown briefly and not dwelt on.
///
/// `sticky` is for the other kind: a condition that lasts an unknown length of time and ends when
/// something happens rather than when a timer expires. A five second notice cannot describe a wait
/// - it either vanishes while the wait continues or lingers after it ends. An empty text with
/// sticky set clears the line.
/// </summary>
public sealed record NoticeMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("sticky")] bool Sticky = false
);

/// <summary>One line of output for the Immediate panel.</summary>
public sealed record ImmediateResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("failed")] bool Failed
);

/// <summary>The line execution is stopped on, or null when nothing is stopped.</summary>
public sealed record SetCurrentLineMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("line")] int? Line
);

/// <summary>Every line in the shown module that carries a breakpoint.</summary>
public sealed record SetBreakpointsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("lines")] int[] Lines,
    [property: JsonPropertyName("module")] string? Module = null,
    [property: JsonPropertyName("project")] string? Project = null,
    [property: JsonPropertyName("clearAll")] bool ClearAll = false
);

/// <summary>
/// One entry in a menu. The index is the item's real position in the editor's own control
/// collection, which is how the page addresses it back; hidden items are skipped but positions are
/// not renumbered around them.
/// </summary>
public sealed record SurfaceMenuItem(
    [property: JsonPropertyName("index")] int Index,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("enabled")] bool Enabled,
    [property: JsonPropertyName("separator")] bool Separator,
    [property: JsonPropertyName("popup")] bool Popup,
    [property: JsonPropertyName("checked")] bool Checked,
    [property: JsonPropertyName("shortcut")] string? Shortcut,
    /// <summary>
    /// A codicon name to draw INSTEAD of the caption, for the entries this product composes rather
    /// than mirrors. Null for everything read from the editor, which has captions and no icons.
    /// The caption is still carried when this is set: it becomes the accessible name, because an
    /// icon on its own is a button a screen reader can only call "button".
    /// </summary>
    [property: JsonPropertyName("icon")] string? Icon = null
);

/// <summary>The items of one menu, named by the path the page asked about.</summary>
public sealed record SetMenuMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("path")] int[] Path,
    [property: JsonPropertyName("items")] SurfaceMenuItem[] Items
);

/// <summary>
/// Which parts of the surface's own chrome are drawn. The menu bar is withdrawn while the surface
/// retreats to the document area, because the native bar is visible then and two menu bars answer
/// the same question twice.
/// </summary>
public sealed record SetChromeMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("menuBar")] bool MenuBar
);

/// <summary>Whether the floating native VBE Immediate window is currently open (#464).</summary>
public sealed record SetNativeImmediateMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("open")] bool Open
);

/// <summary>Drives XLIDE's resumed internal drag/drop mode when an external OS drag re-enters the editor window.</summary>
public sealed record ResumeDocumentDragMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("phase")] string Phase,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("line")] int? Line,
    [property: JsonPropertyName("member")] string? Member,
    [property: JsonPropertyName("kind")] int? Kind,
    [property: JsonPropertyName("isProjectMap")] bool IsProjectMap,
    [property: JsonPropertyName("clientX")] double ClientX,
    [property: JsonPropertyName("clientY")] double ClientY
);

/// <summary>
/// Where the add-in is loaded from, for the surface's About dialog. Only the host can answer it:
/// the page has no filesystem, and the question behind it is always the same one, which is whether
/// the build being looked at is the installed one or a development publish.
/// </summary>
public sealed record SetInstallPathMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("path")] string? Path
);

/// <summary>
/// The system colours, for the colour picker's System half: what each one is called, the value
/// that ASKS for it, and what this machine answers today. Sent once when the surface loads, like
/// the install path - the names do not change and the values only change with the theme, which
/// the picker can afford to learn on the next reload.
///
/// Only the host can answer the third field, which is the whole reason this message exists: a
/// page has no way to ask Windows what a button face is, and a picker whose System list is grey
/// squares is a list of words.
/// </summary>
public sealed record SetSystemColoursMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("colours")] SystemColourEntry[] Colours
);

/// <summary>One system colour: the name the panel shows, the value a property takes, and the
/// CSS this machine resolves it to right now.</summary>
public sealed record SystemColourEntry(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("value")] string Value,
    [property: JsonPropertyName("css")] string Css
);

/// <summary>
/// One property of the selected component, rendered for display. Writable says whether an edit
/// will be attempted, not promised: the editor can still refuse one, and the refusal is reported.
/// Boolean marks a value that offers True and False rather than free text.
/// </summary>
/// <summary>
/// One row of the Properties panel. `Options`, when the type library named them, are the values
/// this property can take - an enum's members, spelled the way the developer writes them - and
/// the row becomes a list rather than a text box. `Boolean` is the same idea from before the
/// typelib was read, kept because True/False needs no library to know.
/// </summary>
public sealed record SurfacePropertyEntry(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("value")] string Value,
    [property: JsonPropertyName("writable")] bool Writable,
    [property: JsonPropertyName("boolean")] bool Boolean,
    [property: JsonPropertyName("options")] string[]? Options = null,
    /// <summary>A colour property's value as CSS, system colours resolved - what a swatch
    /// paints, and what the picker opens on. Null for everything that is not a colour.</summary>
    [property: JsonPropertyName("swatch")] string? Swatch = null,
    /// <summary>True for a PICTURE row, which is edited by choosing a file rather than by
    /// typing: the row offers Browse and Clear instead of a text box.</summary>
    [property: JsonPropertyName("picture")] bool Picture = false,
    /// <summary>The picture itself as a data URI, for the row's thumbnail. Null when the
    /// property holds nothing, or holds something this side cannot turn into pixels.</summary>
    [property: JsonPropertyName("preview")] string? Preview = null
);

/// <summary>
/// The properties of the selected component, with the class name shown in the panel's object
/// header the way the editor's own window names what is selected.
/// </summary>
public sealed record SetPropertiesMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("component")] string Component,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("properties")] SurfacePropertyEntry[] Properties
);

/// <summary>One completion offered to the editor. The kind is the analyzer's vocabulary.</summary>
public sealed record SurfaceCompletionItem(
    [property: JsonPropertyName("label")] string Label,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("detail")] string? Detail,
    [property: JsonPropertyName("documentation")] string? Documentation,
    [property: JsonPropertyName("insertText")] string? InsertText,
    [property: JsonPropertyName("filterText")] string? FilterText,
    [property: JsonPropertyName("sortText")] string? SortText
);

/// <summary>The answer to one completion request, matched to it by its identifier.</summary>
public sealed record CompletionResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("items")] SurfaceCompletionItem[] Items
);

/// <summary>A resolved hover: declaration line, plain-text facts, spans into the live source.</summary>
public sealed record SurfaceHoverPayload(
    [property: JsonPropertyName("signature")] string Signature,
    [property: JsonPropertyName("details")] string[] Details,
    [property: JsonPropertyName("documentation")] string? Documentation,
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End,
    [property: JsonPropertyName("liveExpression")] string? LiveExpression = null,
    [property: JsonPropertyName("liveValue")] string? LiveValue = null
);

/// <summary>The answer to one hover request; a null hover means nothing under the cursor.</summary>
public sealed record HoverResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("hover")] SurfaceHoverPayload? Hover
);

/// <summary>One parameter slot, its label exactly as it appears in the signature line.</summary>
public sealed record SurfaceSignatureParameter(
    [property: JsonPropertyName("label")] string Label,
    [property: JsonPropertyName("documentation")] string? Documentation
);

/// <summary>A resolved call tip: the signature line and which parameter is active.</summary>
public sealed record SurfaceSignatureInfo(
    [property: JsonPropertyName("label")] string Label,
    [property: JsonPropertyName("parameters")] SurfaceSignatureParameter[] Parameters,
    [property: JsonPropertyName("activeParameter")] int ActiveParameter,
    [property: JsonPropertyName("documentation")] string? Documentation,
    [property: JsonPropertyName("details")] string[]? Details
);

/// <summary>The answer to one call-tip request; null means the caret is not inside a call.</summary>
public sealed record SignatureHelpResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("signature")] SurfaceSignatureInfo? Signature
);

/// <summary>A text replacement, offsets into the live source; an insertion has Start == End.</summary>
public sealed record SurfaceTextEdit(
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End,
    [property: JsonPropertyName("text")] string Text
);

/// <summary>The answer to one Smart Enter request: edits, and the caret once they apply.</summary>
public sealed record SmartEnterResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("edits")] SurfaceTextEdit[] Edits,
    [property: JsonPropertyName("caret")] int? Caret
);

/// <summary>The answer to one canonical-case request; no edits means the span was canonical.</summary>
public sealed record CanonicalCaseResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("edits")] SurfaceTextEdit[] Edits
);

/// <summary>The answer to one loop-sync request; at most one edit, the paired rename.</summary>
public sealed record LoopSyncResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("edits")] SurfaceTextEdit[] Edits
);

/// <summary>
/// One quick fix: what to call it, the finding it answers, and the edits that apply it. The code
/// and span are the finding's, so the surface can attach the fix to the squiggle it belongs to.
/// </summary>
public sealed record SurfaceCodeAction(
    [property: JsonPropertyName("title")] string Title,
    [property: JsonPropertyName("isPreferred")] bool IsPreferred,
    [property: JsonPropertyName("code")] string? Code,
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End,
    [property: JsonPropertyName("edits")] SurfaceTextEdit[] Edits,
    /// <summary>
    /// A fix the HOST performs rather than a text edit the page applies: the page posts
    /// `hostAction` with this command and these arguments when the fix is chosen. Applying
    /// annotations to a module's attributes is one - it re-imports the module, which no text
    /// edit can do.
    /// </summary>
    [property: JsonPropertyName("command")] string? Command = null,
    [property: JsonPropertyName("arguments")] string?[]? Arguments = null,
    /// <summary>
    /// Why this fix is WITHHELD, when it is (#187): the engine tried it on a copy of the text
    /// and it left an error the module does not have. The page lists it as withheld with this
    /// reason and never offers it. Null on a fix to offer.
    /// </summary>
    [property: JsonPropertyName("refused"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Refused = null
);

/// <summary>
/// One analyzer rule for the rules modal: its stable code, its words, its default severity, and
/// the override values the analyzer permits. An empty `allowed` renders as fixed - most error
/// rules mirror a VBE compile failure and take no override at all.
/// </summary>
public sealed record SurfaceAnalysisRule(
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("title")] string Title,
    [property: JsonPropertyName("category")] string Category,
    [property: JsonPropertyName("defaultSeverity")] string DefaultSeverity,
    [property: JsonPropertyName("allowed")] string[] Allowed
);

/// <summary>
/// The rules modal's one payload: the catalog and the machine's standing overrides together,
/// because a list of rules with the ticks read from somewhere else is two requests that can
/// disagree. `failed` distinguishes "the engine is not up yet" from a catalog of none.
/// </summary>
public sealed record AnalysisRulesResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("rules")] SurfaceAnalysisRule[] Rules,
    [property: JsonPropertyName("overrides")] IReadOnlyDictionary<string, string> Overrides,
    [property: JsonPropertyName("failed")] bool Failed
);

/// <summary>The answer to one quick-fix request; empty means nothing on that span can be fixed.</summary>
public sealed record CodeActionResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("actions")] SurfaceCodeAction[] Actions
);

/// <summary>
/// One lightbulb candidate's verdict. Applies is spelled out rather than read from a missing
/// refusal, so a field lost on the way can only ever withhold an entry, never offer one.
/// </summary>
public sealed record SurfaceRefactorVerdict(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("applies")] bool Applies,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to the lightbulb's question about its candidate refactorings, in the order they
/// were asked. Empty when there was no answer, which the page reads as none of them vouched for.
/// </summary>
public sealed record RefactoringsResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("verdicts")] SurfaceRefactorVerdict[] Verdicts
);

/// <summary>
/// The answer to one rename: which modules changed and how many uses went in each, or the reason
/// nothing changed. The new text is not sent back - the host has already written it, and the open
/// tabs are refreshed by the ordinary document sync.
/// </summary>
public sealed record RenameResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("oldName")] string? OldName,
    [property: JsonPropertyName("newName")] string? NewName,
    [property: JsonPropertyName("modules")] string[] Modules,
    [property: JsonPropertyName("replaced")] int Replaced,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Introduce Parameter: the name that is now a parameter, the value the callers
/// pass, and how many took it - or the reason nothing changed.
/// </summary>
public sealed record IntroduceParameterResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("parameter")] string? Parameter,
    [property: JsonPropertyName("declaredType")] string? DeclaredType,
    [property: JsonPropertyName("value")] string? Value,
    [property: JsonPropertyName("procedure")] string? Procedure,
    [property: JsonPropertyName("modules")] string[] Modules,
    [property: JsonPropertyName("callSites")] int CallSites,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Move to Module: what moved, where from and to, which modules were rewritten
/// and how many qualified call sites followed it - or the reason nothing moved.
/// </summary>
public sealed record MoveToModuleResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("moved")] string? Moved,
    [property: JsonPropertyName("from")] string? From,
    [property: JsonPropertyName("to")] string? To,
    [property: JsonPropertyName("modules")] string[] Modules,
    [property: JsonPropertyName("requalified")] int Requalified,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Inline Variable: the name that is gone, what stands in its place, and how
/// many uses took it - or the reason nothing changed.
/// </summary>
public sealed record InlineVariableResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("variable")] string? Variable,
    [property: JsonPropertyName("value")] string? Value,
    [property: JsonPropertyName("replaced")] int Replaced,
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Extract Variable: the name it made, the type the analyzer gave it, and
/// whether it needed Set - or the reason nothing was made.
/// </summary>
public sealed record ExtractVariableResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("variable")] string? Variable,
    [property: JsonPropertyName("declaredType")] string? DeclaredType,
    [property: JsonPropertyName("isObject")] bool IsObject,
    [property: JsonPropertyName("expression")] string? Expression,
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Encapsulate Field: what became a property, what the variable behind it is
/// called, and the two members written - or the reason nothing changed.
/// </summary>
public sealed record EncapsulateResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("field")] string? Field,
    [property: JsonPropertyName("backingField")] string? BackingField,
    [property: JsonPropertyName("accessors")] string[] Accessors,
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Implement Interface: whose members were written and which ones, or the reason
/// none were. The new text is not sent back, for the reason a rename's is not.
/// </summary>
public sealed record ImplementResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("interfaces")] string[] Interfaces,
    [property: JsonPropertyName("added")] string[] Added,
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The answer to one Extract Method: what was made, out of what, and the header it was given - or
/// the reason nothing was made. Like a rename, the new text is not sent back: the host has already
/// written it and the open tab is refreshed by the ordinary document sync.
/// </summary>
public sealed record ExtractResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("procedure")] string? Procedure,
    [property: JsonPropertyName("from")] string? From,
    [property: JsonPropertyName("signature")] string? Signature,
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// One place in the workbook: the module, its workbook's display name, and a 1-based line and
/// column into the module's live text.
/// </summary>
public sealed record SurfaceLocation(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("length")] int Length,
    /// <summary>The line it sits on, which is what makes an unopened module renderable.</summary>
    [property: JsonPropertyName("preview")] string? Preview = null,
    /// <summary>read | write | readwrite, from the analyzer; null where nothing classifies.</summary>
    [property: JsonPropertyName("kind")] string? Kind = null
);

/// <summary>
/// The answer to one navigation request: where a symbol is declared, or everywhere it is used.
/// Always within the one workbook, because two workbooks can each hold a Module1.
/// </summary>
public sealed record NavigationResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("locations")] SurfaceLocation[] Locations
);

/// <summary>
/// The answer to one lens's question: how many places in the workbook use a symbol, its
/// declaration aside. Below zero is a count nobody could give - no engine, or no such module -
/// which the lens says in words rather than as "no references".
/// </summary>
public sealed record ReferenceCountResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("count")] int Count
);

/// <summary>
/// One coloured span, offsets into the live source. The type is the analyzer's vocabulary and
/// the only modifier used is defaultLibrary, which marks a host global.
/// </summary>
public sealed record SurfaceSemanticToken(
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End,
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("modifiers")] string[]? Modifiers
);

/// <summary>
/// The answer to one colouring request, in position order. Failed says the module could not be
/// coloured rather than that it has no colour: the surface keeps what it is already showing,
/// because dropping to a plain grammar mid-session reads as the analysis having gone wrong.
/// </summary>
public sealed record SemanticTokensResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("tokens")] SurfaceSemanticToken[] Tokens,
    [property: JsonPropertyName("failed")] bool Failed
);

/// <summary>One symbol in a module's outline, with optional end line, visibility, detail, and child symbols.</summary>
public sealed record SurfaceOutlineProcedure(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("endLine"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? EndLine = null,
    [property: JsonPropertyName("visibility"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Visibility = null,
    [property: JsonPropertyName("detail"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? Detail = null,
    [property: JsonPropertyName("children"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] SurfaceOutlineProcedure[]? Children = null
);

/// <summary>
/// The answer to one outline request: the module's procedures in declaration order, plus the
/// full hierarchical symbol tree for the Outline pane. Failed marks an answer that is a shrug
/// rather than a statement so the page keeps what it already shows.
/// </summary>
public sealed record OutlineResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("procedures")] SurfaceOutlineProcedure[] Procedures,
    [property: JsonPropertyName("failed")] bool Failed = false,
    [property: JsonPropertyName("symbols"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] SurfaceOutlineProcedure[]? Symbols = null,
    [property: JsonPropertyName("fallback"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingDefault
    )] bool Fallback = false
);

/// <summary>One event of a code-window object, with the parameters its handler declares (#101).</summary>
public sealed record SurfaceCodeObjectEvent(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("params")] string Params
);

/// <summary>One entry of the code window's Object list: the name its handlers take, its events,
/// and the one whose handler a pick of the object itself writes.</summary>
public sealed record SurfaceCodeObject(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("events")] SurfaceCodeObjectEvent[] Events,
    [property: JsonPropertyName("defaultEvent")] string? DefaultEvent
);

/// <summary>The answer to one code-objects request. Failed means "no answer", not "no objects".</summary>
public sealed record CodeObjectsResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("objects")] SurfaceCodeObject[] Objects,
    [property: JsonPropertyName("failed")] bool Failed = false
);

/// <summary>
/// What MSForms' own AutoSize makes a control, answered for "Size to Fit".
///
/// The size cannot be worked out on the page - a check box's glyph, a button's chrome and above
/// all a picture drawn at natural size are not in the caption's ink - so the gesture asks the
/// host, which measures and puts the control straight back. Null width and height are a control
/// with no AutoSize to ask about, which is an answer rather than a failure.
/// </summary>
public sealed record DesignerAutoSizeResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height
);

/// <summary>
/// The answer to an import/export request, carried as the JSON the service produced rather than as
/// a shape of its own.
///
/// Passing it through verbatim is deliberate: the xlide api answers the very same string from the
/// very same call, so the dialog cannot be looking at a different plan from the one a harness
/// reads. A shape declared twice is a shape that drifts once.
/// </summary>
public sealed record SyncResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("json")] string Json
);

/// <summary>
/// The change log's answer to something the pane asked, carried as the route's own JSON so the
/// pane and the xlide api are reading one reply rather than two shapes that can disagree.
/// </summary>
public sealed record ChangesResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("json")] string Json
);

/// <summary>
/// The api door's answer to the agent card: whether it is open, and the address it hands out.
/// Carried as JSON for the same reason the change log's is - one shape, read in one place.
/// </summary>
public sealed record ApiResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("json")] string Json
);

/// <summary>
/// One number, meaning "the change log has moved on since you last read it". Carries nothing
/// else on purpose: the pane's counts are whole-text comparisons and are never computed on the
/// write path, so this is a tap on the shoulder rather than an update.
/// </summary>
public sealed record ChangesStampMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("stamp")] int Stamp
);

/// <summary>
/// The Source Control pane's answer, carried as the scm route's own JSON for the same reason the
/// change log's is: one reply shape, read by the pane and the api alike.
/// </summary>
public sealed record ScmResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("json")] string Json
);

/// <summary>
/// One number, meaning "the folder or the repository has moved on since you last read it": a
/// save exported, a commit landed, or the watcher saw a checkout, a pull, or an edit made in
/// another editor. Carries nothing else, because a status is git and a diff per module, and
/// neither belongs on the write path.
/// </summary>
public sealed record ScmStampMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("stamp")] int Stamp
);

/// <summary>Answers a Power Query UI request with the powerquery route's JSON payload.</summary>
public sealed record PowerQueryResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("json")] string Json
);

/// <summary>Notifies the page that workbook Power Queries changed since it last fetched.</summary>
public sealed record PowerQueryStampMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("stamp")] int Stamp
);

/// <summary>Asks an active Power Query code tab to apply its buffered formula to Excel, then save.</summary>
public sealed record PowerQueryApplySaveMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("queryName")] string QueryName,
    [property: JsonPropertyName("project")] string? Project
);

/// <summary>Asks the page to format the active VBA module with Code Style rules before saving (#570).</summary>
public sealed record FormatBeforeSaveMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("project")] string? Project
);

/// <summary>
/// The project's own words for the tokenizer: names that denote types and names that denote
/// procedures, so a name reads as what it is wherever it appears.
/// </summary>
public sealed record SetLanguageFactsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("types")] string[] Types,
    [property: JsonPropertyName("procedures")] string[] Procedures
);

/// <summary>
/// One structured comment tag (<c>'TODO</c>, <c>'BUG</c>, <c>'FIXME</c>, <c>'NOTE</c>,
/// <c>'HACK</c>, <c>'TAG</c>, with optional <c>|Category|Subcategory</c>) for the Tags pane (#352).
/// </summary>
public sealed record SurfaceCodeTag(
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("tag")] string Tag,
    [property: JsonPropertyName("category")] string? Category,
    [property: JsonPropertyName("subcategory")] string? Subcategory,
    [property: JsonPropertyName("text")] string Text
);

/// <summary>Replaces the Tags pane's full list across all open non-ignored projects.</summary>
public sealed record SetTagsMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("tags")] SurfaceCodeTag[] Tags
);

/// <summary>Result of a project reference map request (#494).</summary>
public sealed record ReferenceMapResultMessage(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("map")] ReferenceMapResult? Map,
    [property: JsonPropertyName("error")] string? Error = null
);

/// <summary>
/// Serialisation for surface messages. Source generated, because ahead-of-time compilation has no
/// reflection to fall back on and a message type that is not registered here fails at run time
/// rather than at build time.
/// </summary>
[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase)]
[JsonSerializable(typeof(OpenDocumentMessage))]
[JsonSerializable(typeof(FormMarkupMessage))]
[JsonSerializable(typeof(FormMarkupBox))]
[JsonSerializable(typeof(FormMarkupControl))]
[JsonSerializable(typeof(FormMarkupAppliedMessage))]
[JsonSerializable(typeof(FormMarkupLintMessage))]
[JsonSerializable(typeof(DesignerApplySaveMessage))]
[JsonSerializable(typeof(FormMarkupLintFinding))]
[JsonSerializable(typeof(FormMarkupVocabularyMessage))]
[JsonSerializable(typeof(FormMarkupKind))]
[JsonSerializable(typeof(FormMarkupProperty))]
[JsonSerializable(typeof(FormMarkupEnumMember))]
[JsonSerializable(typeof(ClearDocumentMessage))]
[JsonSerializable(typeof(RenameProjectMessage))]
[JsonSerializable(typeof(SetDiagnosticsMessage))]
[JsonSerializable(typeof(RevealLineMessage))]
[JsonSerializable(typeof(SetCaretMessage))]
[JsonSerializable(typeof(SetModulesMessage))]
[JsonSerializable(typeof(SetSettingsMessage))]
[JsonSerializable(typeof(SetLocalsMessage))]
[JsonSerializable(typeof(SetLocalValueResultMessage))]
[JsonSerializable(typeof(SurfaceLocalRow))]
[JsonSerializable(typeof(ConfirmCloseMessage))]
[JsonSerializable(typeof(ConfirmBreakEditMessage))]
[JsonSerializable(typeof(SetUiStateMessage))]
[JsonSerializable(typeof(SetWatchesMessage))]
[JsonSerializable(typeof(SurfaceWatchRow))]
[JsonSerializable(typeof(SetDebugStateMessage))]
[JsonSerializable(typeof(ObLibraryRow))]
[JsonSerializable(typeof(ObTypeRow))]
[JsonSerializable(typeof(ObMemberRow))]
[JsonSerializable(typeof(ObLibrariesResultMessage))]
[JsonSerializable(typeof(ObTypesResultMessage))]
[JsonSerializable(typeof(ObMembersResultMessage))]
[JsonSerializable(typeof(SetThemeMessage))]
[JsonSerializable(typeof(SearchResultMessage))]
[JsonSerializable(typeof(SurfaceSearchMatch))]
[JsonSerializable(typeof(SetFindingsMessage))]
[JsonSerializable(typeof(SetAnalysisStatusMessage))]
[JsonSerializable(typeof(SetProjectsMessage))]
[JsonSerializable(typeof(SetTestsMessage))]
[JsonSerializable(typeof(SyncDocumentMessage))]
[JsonSerializable(typeof(ResendDocumentMessage))]
[JsonSerializable(typeof(AdoptLinesMessage))]
[JsonSerializable(typeof(EditorCommandMessage))]
[JsonSerializable(typeof(NoticeMessage))]
[JsonSerializable(typeof(ImmediateResultMessage))]
[JsonSerializable(typeof(SetCurrentLineMessage))]
[JsonSerializable(typeof(SetBreakpointsMessage))]
[JsonSerializable(typeof(SetMenuMessage))]
[JsonSerializable(typeof(SetChromeMessage))]
[JsonSerializable(typeof(SetNativeImmediateMessage))]
[JsonSerializable(typeof(ResumeDocumentDragMessage))]
[JsonSerializable(typeof(SetInstallPathMessage))]
[JsonSerializable(typeof(Xlide.Vbe.Shim.Updates.SetUpdateMessage))]
[JsonSerializable(typeof(Xlide.Vbe.Shim.Updates.UpdateStateReply))]
[JsonSerializable(typeof(SetSystemColoursMessage))]
[JsonSerializable(typeof(SystemColourEntry))]
[JsonSerializable(typeof(SurfaceMenuItem))]
[JsonSerializable(typeof(SetPropertiesMessage))]
[JsonSerializable(typeof(SurfacePropertyEntry))]
[JsonSerializable(typeof(CompletionResultMessage))]
[JsonSerializable(typeof(SurfaceCompletionItem))]
[JsonSerializable(typeof(HoverResultMessage))]
[JsonSerializable(typeof(SurfaceHoverPayload))]
[JsonSerializable(typeof(SignatureHelpResultMessage))]
[JsonSerializable(typeof(SurfaceSignatureInfo))]
[JsonSerializable(typeof(SurfaceSignatureParameter))]
[JsonSerializable(typeof(SurfaceTextEdit))]
[JsonSerializable(typeof(SmartEnterResultMessage))]
[JsonSerializable(typeof(CanonicalCaseResultMessage))]
[JsonSerializable(typeof(LoopSyncResultMessage))]
[JsonSerializable(typeof(ChangesResultMessage))]
[JsonSerializable(typeof(ApiResultMessage))]
[JsonSerializable(typeof(ChangesStampMessage))]
[JsonSerializable(typeof(ScmResultMessage))]
[JsonSerializable(typeof(ScmStampMessage))]
[JsonSerializable(typeof(PowerQueryResultMessage))]
[JsonSerializable(typeof(PowerQueryStampMessage))]
[JsonSerializable(typeof(PowerQueryApplySaveMessage))]
[JsonSerializable(typeof(FormatBeforeSaveMessage))]
[JsonSerializable(typeof(CodeStyleSettings))]
[JsonSerializable(typeof(CodeStyleRuleOverride))]
[JsonSerializable(typeof(CodeStyleAutoStyleSettings))]
[JsonSerializable(typeof(SurfaceCodeAction))]
[JsonSerializable(typeof(CodeActionResultMessage))]
[JsonSerializable(typeof(SurfaceRefactorVerdict))]
[JsonSerializable(typeof(RefactoringsResultMessage))]
[JsonSerializable(typeof(SurfaceAnalysisRule))]
[JsonSerializable(typeof(AnalysisRulesResultMessage))]
[JsonSerializable(typeof(SurfaceSemanticToken))]
[JsonSerializable(typeof(SemanticTokensResultMessage))]
[JsonSerializable(typeof(RenameResultMessage))]
[JsonSerializable(typeof(ExtractResultMessage))]
[JsonSerializable(typeof(ImplementResultMessage))]
[JsonSerializable(typeof(EncapsulateResultMessage))]
[JsonSerializable(typeof(ExtractVariableResultMessage))]
[JsonSerializable(typeof(InlineVariableResultMessage))]
[JsonSerializable(typeof(MoveToModuleResultMessage))]
[JsonSerializable(typeof(IntroduceParameterResultMessage))]
[JsonSerializable(typeof(SurfaceLocation))]
[JsonSerializable(typeof(NavigationResultMessage))]
[JsonSerializable(typeof(ReferenceCountResultMessage))]
[JsonSerializable(typeof(SurfaceOutlineProcedure))]
[JsonSerializable(typeof(OutlineResultMessage))]
[JsonSerializable(typeof(ReferenceMapResultMessage))]
[JsonSerializable(typeof(CodeObjectsResultMessage))]
[JsonSerializable(typeof(DesignerAutoSizeResultMessage))]
[JsonSerializable(typeof(SyncResultMessage))]
[JsonSerializable(typeof(SetLanguageFactsMessage))]
[JsonSerializable(typeof(SurfaceCodeTag))]
[JsonSerializable(typeof(SetTagsMessage))]
[JsonSerializable(typeof(SurfaceCallStackFrame))]
[JsonSerializable(typeof(SetCallStackMessage))]
[JsonSerializable(typeof(SurfaceProject))]
[JsonSerializable(typeof(SurfaceComponent))]
[JsonSerializable(typeof(SurfaceFinding))]
[JsonSerializable(typeof(EditorMarker))]
public sealed partial class EditorMessageContext : JsonSerializerContext;
