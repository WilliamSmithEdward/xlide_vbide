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
    private readonly nint _host;
    private OverlayWindow? _overlay;
    private WebView2Surface? _browser;

    /// <summary>The page itself, for the xlide api's eval route.</summary>
    internal WebView2Surface? Browser => _browser;

    /// <summary>
    /// The overlay the page is drawn in - NOT <see cref="Host"/>, which is the document area
    /// the overlay is a child of. The surface covers more than the document area (it draws
    /// the menu bar and the toolbar), so a screenshot crop that used the parent landed tens
    /// of pixels high.
    /// </summary>
    internal nint SurfaceWindow => _overlay?.Handle ?? 0;

    /// <summary>
    /// One open module as this surface mirrors it: the workbook it belongs to (display name,
    /// the identity the page's tabs use), the text as last agreed, and whether the developer
    /// has typed something that has not been written back yet.
    /// </summary>
    private sealed class OpenDoc
    {
        public required string Module { get; set; }
        public string? Project { get; init; }
        public required string Text { get; set; }
        public bool Unwritten { get; set; }
        public bool WriteRefused { get; set; }

        /// <summary>
        /// Whether the engine mirrors this document's text, which is what makes an edit worth
        /// sending as ranges: the engine applies ranges only to a mirror. The first edit sends the
        /// whole text instead, so a module opened and only read costs the engine nothing.
        /// </summary>
        public bool Mirrored { get; set; }

        /// <summary>
        /// The number of the last text this side sent the page (an open or a sync). The page
        /// stamps its edits with the one it holds; an edit stamped with an older number was made
        /// against text the shadow no longer holds, and applying it would corrupt it (#105).
        /// </summary>
        public int Seq { get; set; }

        /// <summary>The last text written for this document, by reference, and the lines the VBE
        /// rewrote in it, kept so a rewrite can be shown once the caret leaves its line.</summary>
        public string? LastWritten { get; set; }
        public AdoptedLine[]? StoredLines { get; set; }
    }

    /// <summary>
    /// Every module the surface holds live, keyed by (workbook, module). One model per key on
    /// the page, one mirror per key here - two workbooks' Module1 are two documents (decision
    /// 12), where a name-keyed table would have merged them.
    /// </summary>
    private readonly Dictionary<string, OpenDoc> _docs = [with(StringComparer.Ordinal)];

    /// <summary>The active document's key - the module the native active pane shows.</summary>
    private string? _activeKey;

    /// <summary>The identity two documents are the same by, spelled like the page's tab key.</summary>
    private static string DocKey(string module, string? project) =>
        $"{(project ?? string.Empty).ToLowerInvariant()}\0{module.ToLowerInvariant()}";

    private OpenDoc? ActiveDoc => _activeKey is { } key && _docs.TryGetValue(key, out var doc) ? doc : null;

    /// <summary>
    /// Messages waiting for the page to be ready, newest per kind, in the order the kinds were
    /// first sent.
    ///
    /// Everything the host has to say arrives before the page can hear it. The engine answers in
    /// tens of milliseconds and the page takes a couple of seconds, so the module's text, its
    /// squiggles, and the first findings are all produced while there is nothing listening.
    /// Dropping them left a surface that was correctly positioned and permanently empty, which
    /// reads as a rendering fault rather than as messages that arrived too early.
    ///
    /// Only the newest of each kind is kept, because each one replaces the last: there is no value
    /// in replaying three sets of findings to a page that has seen none of them. Order is kept
    /// because there is one dependency between kinds: loading a document resets the model, and
    /// squiggles set against the model being replaced go with it.
    /// </summary>
    private readonly Dictionary<string, string> _pending = [];
    private readonly List<string> _pendingOrder = [];

    /// <summary>
    /// How long after the last keystroke the module is written back.
    ///
    /// Long enough that typing a word is one write rather than five, short enough that tabbing away
    /// or reaching for the mouse has already saved. Anything that must see the text sooner flushes
    /// explicitly rather than waiting for this.
    /// </summary>
    private const uint WriteDelayMilliseconds = 400;

    /// <summary>
    /// Asked whether a document's edits should wait for the caret to leave the line rather than
    /// for a pause in typing: true while its host document has AutoSave on (#94). Module and
    /// project display name.
    /// </summary>
    public Func<string, string?, bool>? CommitsOnLineLeave { get; set; }

    /// <summary>Typing is held for the caret to leave its line; see <see cref="CommitsOnLineLeave"/>.</summary>
    private (string DocKey, int CaretLine)? _heldForLineLeave;

    /// <summary>
    /// How long the typing rests before the live analysis pass. Just inside the write delay, so
    /// findings refresh from the text as typed without waiting for the module write-back. A
    /// large module waits longer: its pass costs more, and running it between keystrokes is
    /// what a completion would otherwise queue behind. Leaving the line runs it at once.
    /// </summary>
    private const uint LiveAnalysisDelayMilliseconds = 350;
    private const uint LiveAnalysisDelayLargeMilliseconds = 1500;
    private const int LargeModuleCharacters = 200_000;

    /// <summary>True when the text changed since the last live pass, the line-leave trigger's gate.</summary>
    private bool _changedSinceLiveAnalysis;
    private bool _loaded;

    private EditorSurface(nint host) => _host = host;

    /// <summary>The window this surface is a child of, which is the editor's document area.</summary>
    public nint Host => _host;

    /// <summary>The active module - the one the native active pane shows - or null when nothing is.</summary>
    public string? Module => ActiveDoc?.Module;

    /// <summary>The active module's workbook, by the display name the page's tabs use.</summary>
    public string? Project => ActiveDoc?.Project;

    /// <summary>Raised when the surface reports the developer changed a module's text:
    /// (module, workbook display name or null, the whole text).</summary>
    public Action<string, string?, string>? TextChanged { get; set; }

    /// <summary>Raised when the developer picks a module, with the workbook when the picker
    /// knows it (the tree does; the tab strip does not yet). The third value is the FACE:
    /// null or "code" activates the module's code pane, "design" a form's designer tab.</summary>
    public Action<string, string?, string?>? ModuleRequested { get; set; }

    /// <summary>Raised when the developer wants to be taken to a place, with the workbook when
    /// the asker knows it.</summary>
    public Action<string, int, int, string?>? NavigateRequested { get; set; }

    /// <summary>Raised when the developer chooses a command the editor owns.</summary>
    /// <summary>
    /// A command the host runs, and the file it is about when it is about one - a dialog
    /// raised from a workbook's row in the tree names that workbook.
    /// </summary>
    public Action<string, string?>? CommandRequested { get; set; }

    /// <summary>Raised when the developer enters a line in the Immediate panel.</summary>
    public Action<string>? EvaluateRequested { get; set; }

    /// <summary>Raised when the developer asks for the last rename to be put back.</summary>
    public Action<int>? RenameUndoRequested { get; set; }

    /// <summary>Raised with an address the page wants opened outside itself.</summary>
    public Action<string>? ExternalOpenRequested { get; set; }

    /// <summary>Raised with the update dialog's choice: check, install, skip, notes or cancel.</summary>
    public Action<string>? UpdateActionRequested { get; set; }

    /// <summary>Raised when the page wants a module's text without being taken to it.</summary>
    public Action<string, string?>? DocumentRequested { get; set; }

    /// <summary>Raised when the page wants a form's design as markup, for the markup tab.</summary>
    public Action<string, string?>? FormMarkupRequested { get; set; }

    /// <summary>Raised when the developer applies the markup tab's document to the form:
    /// (module, workbook display or null, the whole document).</summary>
    public Action<string, string?, string>? FormMarkupApplyRequested { get; set; }

    /// <summary>Raised as the developer types in the markup tab, for the squiggles:
    /// (module, workbook display or null, the document as it stands).</summary>
    public Action<string, string?, string>? FormMarkupLintRequested { get; set; }

    /// <summary>Raised when the markup tab wants the language's vocabulary - the kinds and their
    /// properties its completions and hovers answer from: (module, workbook display or null).
    /// The module names a live form, which is what lets the Form's own entry be described.</summary>
    public Action<string, string?>? FormMarkupVocabularyRequested { get; set; }

    /// <summary>Raised by a double-click on the canvas: (module, workbook display or null,
    /// control name or null for the form itself). The host writes or shows the default
    /// event handler, the native designer's own gesture.</summary>
    public Action<string, string?, string?>? DesignerEventStubRequested { get; set; }

    /// <summary>A Tests pane gesture: the verb, the test it names, the file it is scoped to,
    /// and the tag and outcome facets narrowing a run (comma lists, null when off).</summary>
    public Action<string, string?, string?, string?, string?>? TestsActionRequested { get; set; }

    /// <summary>Raised when the Tags pane asks for the latest project-wide tags (true to force a fresh scan).</summary>
    public Action<bool>? TagsRequested { get; set; }

    /// <summary>Raised when the canvas selection changes: (module, workbook display or
    /// null, control name or null for the form itself). The Properties panel follows.</summary>
    public Action<string, string?, string?>? DesignerSelectionRequested { get; set; }

    /// <summary>
    /// Raised by Bring to Front / Send to Back on the canvas: (module, workbook display or null,
    /// control, true for the front). This one writes the MODEL rather than the document, and
    /// deliberately: MSForms' Controls collection does not follow ZOrder (measured), so the walk
    /// cannot see a control's depth and the markup has no way to say it.
    /// </summary>
    public Action<string, string?, string, bool>? DesignerZOrderRequested { get; set; }

    /// <summary>
    /// Raised when a designer surface writes one of a control's properties straight at the model:
    /// (module, workbook display or null, control, property, value). The tab-order dialog is what
    /// asks - reordering is a TabIndex write, and MSForms renumbers the rest of the container
    /// itself - and it goes through the same SetControlProperty the panel and the api use.
    /// </summary>
    public Action<string, string?, string, string, string>? DesignerSetPropertyRequested { get; set; }

    /// <summary>Raised with the panel that is showing, and whether the panel is open.</summary>
    public Action<string, bool>? PanelChanged { get; set; }

    /// <summary>Raised when the developer opens a menu, with the path to it; empty is the bar.</summary>
    public Action<int[]>? MenuRequested { get; set; }

    /// <summary>Raised when the developer chooses a menu item, with the path to it.</summary>
    public Action<int[]>? MenuExecuteRequested { get; set; }

    /// <summary>Raised when the developer edits a property: component, property name, new value.</summary>
    public Action<string, string, string>? PropertyEditRequested { get; set; }

    /// <summary>Raised when the developer presses Browse on a PICTURE row: component, property.
    /// The host raises the machine's file dialog, because a page cannot hand back a path.</summary>
    public Action<string, string>? PicturePickRequested { get; set; }

    /// <summary>Raised when the developer selects a component in the explorer without opening it.</summary>
    public Action<string, string?>? ComponentSelected { get; set; }

    /// <summary>Raised when the developer closes a module's tab, with its workbook when the
    /// tab carries one. The third value is their answer for unsaved changes - "save" or
    /// "discard" - and null on the first ask, before any question has been put. The fourth is
    /// the face the tab shows: "design" closes a designer tab, which has no unsaved-text ask.</summary>
    public Action<string, string?, string?, string?>? ModuleCloseRequested { get; set; }

    /// <summary>Raised when the developer changed a setting in the page's dialog.</summary>
    public Action<ProductSettings>? SettingsChangeRequested { get; set; }
    public Action? ResetAllSettingsRequested { get; set; }
    public Action<string, string>? UiStateChangeRequested { get; set; }
    public Action<bool>? HotkeyRecordingChanged { get; set; }

    /// <summary>
    /// Raised when the page starts showing a theme: at load, when the setting changes, and when
    /// Windows changes mode under "system". True is light. The frames follow it (#114).
    /// </summary>
    public Action<bool, string?, string?>? ThemeShown { get; set; }

    /// <summary>
    /// Raised when the developer asks for a new component: (kind, workbook). Kind is 1 module,
    /// 2 class, 3 form; the workbook names the project whose menu asked, or null for the active
    /// one.
    /// </summary>
    public Action<int, string?>? ComponentInsertRequested { get; set; }

    /// <summary>
    /// Raised when the developer has confirmed removing a component: (name, workbook). The page
    /// asks the question; by the time this is raised the answer was Remove.
    /// </summary>
    public Action<string, string?, bool>? ComponentRemoveRequested { get; set; }

    /// <summary>
    /// Raised when the developer asks to export a single component to disk: (name, workbook).
    /// </summary>
    public Action<string, string?>? ComponentExportRequested { get; set; }

    /// <summary>
    /// Raised when a component or procedure row drag leaves the editor window toward an external
    /// drop target: (name, workbook, asText, line, member).
    /// </summary>
    public Action<string, string?, bool, int?, string?>? ComponentDragExportRequested { get; set; }

    /// <summary>
    /// Raised when the developer drags an exportable component onto another open project in the
    /// Project Explorer to copy it there: (componentName, sourceProject, targetProject) (#493).
    /// </summary>
    public Action<string, string?, string>? ComponentCopyToProjectRequested { get; set; }

    /// <summary>Raised when the page requests a project's reference map: (requestId, projectDisplayName) (#494).</summary>
    public Action<int, string?>? ReferenceMapRequested { get; set; }

    /// <summary>Raised when the page asks to save a formatted reference map file: (project, ext, content) (#494).</summary>
    public Action<string, string, string>? SaveReferenceMapRequested { get; set; }

    /// <summary>Raised when a project row drag leaves the window to export a full reference map .txt (#494).</summary>
    public Action<string>? ProjectDragReferenceMapRequested { get; set; }

    /// <summary>A host-performed fix or menu action the page chose: the command and its string arguments.</summary>
    public Action<string, string?[]>? HostActionRequested { get; set; }

    /// <summary>Raised when the editor wants completions: request identifier, caret offset, optional trigger character.</summary>
    public Action<int, int, string?>? CompletionRequested { get; set; }

    /// <summary>Raised when the page asks what the identifier at an offset is: (requestId, offset).</summary>
    public Action<int, int>? HoverRequested { get; set; }

    /// <summary>Raised when the page asks for the call tip at an offset: (requestId, offset).</summary>
    public Action<int, int>? SignatureHelpRequested { get; set; }

    /// <summary>Raised when the page asks what Enter should leave behind: (requestId, offset).</summary>
    public Action<int, int>? SmartEnterRequested { get; set; }

    /// <summary>
    /// Raised when the Immediate entry line asks one of the code window's three questions (#97):
    /// the kind ("completion", "hover" or "signatureHelp"), request id, the line, and the offset
    /// into it. Answered through the same ShowCompletions, ShowHover and ShowSignatureHelp.
    /// </summary>
    public Action<string, int, string, int, string?>? ImmediateQuestionAsked { get; set; }

    /// <summary>The page's window took the focus back: the developer returned to the editor.</summary>
    public Action? SurfaceFocused { get; set; }

    /// <summary>
    /// Raised when the page asks for case corrections:
    /// (requestId, start, end, single, completeHeader).
    /// </summary>
    public Action<int, int, int, bool, bool>? CanonicalCaseRequested { get; set; }

    /// <summary>Raised when the page asks for the paired loop rename: (requestId, offset).</summary>
    public Action<int, int>? LoopSyncRequested { get; set; }

    /// <summary>The Changes pane asking the change log something. Read-only, always.</summary>
    public Action<int, IReadOnlyDictionary<string, string>>? ChangesRequested { get; set; }

    /// <summary>
    /// The Source Control pane asking for a status, a commit, a comparison: (requestId, the
    /// route's own arguments, the body - module names one per line). The sync shape, because a
    /// commit and an import name rows the way an apply does.
    /// </summary>
    public Action<int, IReadOnlyDictionary<string, string>, string>? ScmRequested { get; set; }

    /// <summary>The Power Query Explorer, Modal Editor, or Code Tab asking the host Excel workbook for Power Query operations.</summary>
    public Action<int, IReadOnlyDictionary<string, string>, string>? PowerQueryRequested { get; set; }

    /// <summary>Notifies the host whether the Power Query modal workbench is currently open so Ctrl+S routes to it.</summary>
    public Action<bool>? PowerQueryModalStateChanged { get; set; }

    /// <summary>Notifies the host whether any Power Query drafts have unapplied edits so Save flushes them first.</summary>
    public Action<bool>? PowerQueryDirtyStateChanged { get; set; }

    /// <summary>The agent card asking about the api door, or asking it to move.</summary>
    public Action<int, IReadOnlyDictionary<string, string>>? ApiRequested { get; set; }

    /// <summary>Raised when the page asks what can be fixed over a span: (requestId, start, end).</summary>
    /// <summary>Request id, start and end offsets, and the module and workbook when the asker names one (the Problems pane); null for the shown module.</summary>
    public Action<int, int, int, string?, string?>? CodeActionsRequested { get; set; }

    /// <summary>
    /// The lightbulb asking which of its candidate refactorings would go through, before it offers
    /// any: the request id and the candidates, already checked at this boundary.
    /// </summary>
    public Action<int, Xlide.Vbe.Core.Engine.EngineRefactorCandidate[]>? RefactoringsRequested { get; set; }

    /// <summary>The page asking for the analyzer rule catalog and the standing overrides.</summary>
    public Action<int>? AnalysisRulesRequested { get; set; }

    /// <summary>
    /// The page asking for an inline suppression: (module, project, 1-based line, code). The
    /// module need not be open - the problems pane lists findings from every module.
    /// </summary>
    public Action<string, string?, int, string>? SuppressFindingRequested { get; set; }

    /// <summary>The page changing one rule's machine-wide severity: (code, severity).</summary>
    public Action<string, string>? RuleSeverityChangeRequested { get; set; }

    /// <summary>
    /// Raised when the page asks where a symbol is declared or used:
    /// (requestId, offset, wantsReferences, includeDeclaration, moduleName or null, workbook or
    /// null). A named module is the one asked about, whichever is showing; unnamed, it is the
    /// shown one.
    /// </summary>
    public Action<int, int, bool, bool, string?, string?>? NavigationRequested { get; set; }

    /// <summary>
    /// Raised when a lens asks how many places use a symbol: (requestId, moduleName, workbook or
    /// null, offset).
    /// </summary>
    public Action<int, string, string?, int>? ReferenceCountRequested { get; set; }

    /// <summary>Raised when the page asks for a module's procedures: (requestId, moduleName,
    /// workbook or null).</summary>
    public Action<int, string, string?>? OutlineRequested { get; set; }

    /// <summary>The code window's Object list asked for: (requestId, module, project display,
    /// the module's text on the page) (#101).</summary>
    public Action<int, string, string?, string?>? CodeObjectsRequested { get; set; }

    /// <summary>
    /// An event picked in the code window's Procedure list: (module, project display, object,
    /// event). The handler is gone to, and written first when the module has none (#101).
    /// </summary>
    public Action<string, string?, string, string>? EventHandlerRequested { get; set; }

    /// <summary>The canvas asking what AutoSize would make a control: (request id, form, workbook
    /// display name or null, control). Answered through <see cref="ShowDesignerAutoSize"/>.</summary>
    public Action<int, string, string?, string>? DesignerAutoSizeRequested { get; set; }

    /// <summary>Raised when the page asks for a module's colouring: (requestId, moduleName,
    /// workbook or null).</summary>
    public Action<int, string, string?>? SemanticTokensRequested { get; set; }

    /// <summary>Raised when the page asks to rename a symbol: (requestId, offset, newName).</summary>
    public Action<int, int, string>? RenameRequested { get; set; }

    /// <summary>Raised when the page asks to rename a MODULE and everything that names it:
    /// (requestId, moduleName, workbook or null, newName).</summary>
    public Action<int, string, string?, string>? ModuleRenameRequested { get; set; }

    /// <summary>Raised when the page asks to lift selected lines into their own procedure:
    /// (requestId, startLine, endLine, newName). Lines are 1-based and inclusive.</summary>
    public Action<int, int, int, string>? ExtractMethodRequested { get; set; }

    /// <summary>Raised when the page asks for the stubs a class owes an interface it declares:
    /// (requestId, interface name, or null for every one it declares).</summary>
    public Action<int, string?>? ImplementInterfaceRequested { get; set; }

    /// <summary>Raised when the page asks to put a property pair in front of a module variable:
    /// (requestId, the variable's name).</summary>
    public Action<int, string>? EncapsulateFieldRequested { get; set; }

    /// <summary>Raised when the page asks to give a selected expression a name:
    /// (requestId, startOffset, endOffset, newName). Offsets are into the module live text.</summary>
    public Action<int, int, int, string>? ExtractVariableRequested { get; set; }

    /// <summary>Raised when the page asks to replace a local with what it was assigned:
    /// (requestId, offset of the name).</summary>
    public Action<int, int>? InlineVariableRequested { get; set; }

    /// <summary>Raised when the page asks to move a procedure into another module:
    /// (requestId, offset inside the procedure, target module name).</summary>
    public Action<int, int, string>? MoveToModuleRequested { get; set; }

    /// <summary>Raised when the page asks to turn a local into a parameter:
    /// (requestId, offset of the local's name).</summary>
    public Action<int, int>? IntroduceParameterRequested { get; set; }

    /// <summary>
    /// Runs an action on the host thread, which owns the browser and the object model. FALSE
    /// means there was nowhere to queue it and it will never run.
    ///
    /// THE NULL OVERLAY USED TO SWALLOW THE ACTION IN SILENCE - `_overlay?.` and nothing else -
    /// and the caller then waited its whole three-second budget for work that had gone nowhere,
    /// and was told "the host thread has not answered... that usually means VBA is running your
    /// code". Measured at session teardown on 2026-08-29, where every in-flight request got that
    /// message while the truth was that the surface was being taken down. Saying so costs one
    /// bool and turns a misleading wait into an immediate, honest refusal.
    /// </summary>
    public bool RunOnHostThread(Action action)
    {
        if (_overlay is { } overlay)
        {
            return overlay.RunOnHostThread(action);
        }

        Log.Info("editor surface: an action for the host thread was dropped, there is no overlay");
        return false;
    }

    /// <summary>The marshal queue's depth and drain/enqueue ages, for the stats route to serve
    /// when a request has timed out and laneHolder cannot say why. Zeroed shape when the overlay
    /// is not up yet.</summary>
    public (int Depth, long LastDrainAgeMs, long LastEnqueueAgeMs) MarshalQueueState() =>
        _overlay?.MarshalQueueState() ?? (0, -1, -1);

    /// <summary>Answers one completion request. Never held: an answer outlives no keystroke.</summary>
    public void ShowCompletions(int requestId, SurfaceCompletionItem[] items)
    {
        ArgumentNullException.ThrowIfNull(items);

        if (!_loaded)
        {
            return;
        }

        // The request was already logged with its item count; this line proves the answer made it
        // back across the thread marshal and onto the wire to the page.
        Log.Info($"completion: delivering {requestId}");

        Post(
            JsonSerializer.Serialize(
                new CompletionResultMessage("completionResult", requestId, items),
                EditorMessageContext.Default.CompletionResultMessage
            )
        );
    }

    /// <summary>Answers one hover request. Never held: a hover outlives no cursor move.</summary>
    public void ShowHover(int requestId, SurfaceHoverPayload? hover)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new HoverResultMessage("hoverResult", requestId, hover),
                EditorMessageContext.Default.HoverResultMessage
            )
        );
    }

    /// <summary>Answers one call-tip request. Never held: a tip outlives no keystroke.</summary>
    public void ShowSignatureHelp(int requestId, SurfaceSignatureInfo? signature)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SignatureHelpResultMessage("signatureHelpResult", requestId, signature),
                EditorMessageContext.Default.SignatureHelpResultMessage
            )
        );
    }

    /// <summary>Answers one Smart Enter request. Never held: an answer outlives no keystroke.</summary>
    public void ShowSmartEnter(int requestId, SurfaceTextEdit[] edits, int? caret)
    {
        ArgumentNullException.ThrowIfNull(edits);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SmartEnterResultMessage("smartEnterResult", requestId, edits, caret),
                EditorMessageContext.Default.SmartEnterResultMessage
            )
        );
    }

    /// <summary>Answers one canonical-case request. Never held.</summary>
    public void ShowCanonicalCase(int requestId, SurfaceTextEdit[] edits)
    {
        ArgumentNullException.ThrowIfNull(edits);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new CanonicalCaseResultMessage("canonicalCaseResult", requestId, edits),
                EditorMessageContext.Default.CanonicalCaseResultMessage
            )
        );
    }

    /// <summary>Answers one loop-sync request. Never held.</summary>
    public void ShowLoopSync(int requestId, SurfaceTextEdit[] edits)
    {
        ArgumentNullException.ThrowIfNull(edits);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new LoopSyncResultMessage("loopSyncResult", requestId, edits),
                EditorMessageContext.Default.LoopSyncResultMessage
            )
        );
    }

    /// <summary>Answers one quick-fix request. Never held: the caret moves and the offer lapses.</summary>
    /// <summary>Answers one rules-modal request: the catalog and the standing overrides.</summary>
    public void ShowAnalysisRules(
        int requestId,
        SurfaceAnalysisRule[] rules,
        IReadOnlyDictionary<string, string> overrides,
        bool failed
    )
    {
        ArgumentNullException.ThrowIfNull(rules);
        ArgumentNullException.ThrowIfNull(overrides);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new AnalysisRulesResultMessage("analysisRulesResult", requestId, rules, overrides, failed),
                EditorMessageContext.Default.AnalysisRulesResultMessage
            )
        );
    }

    public void ShowCodeActions(int requestId, SurfaceCodeAction[] actions)
    {
        ArgumentNullException.ThrowIfNull(actions);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new CodeActionResultMessage("codeActionResult", requestId, actions),
                EditorMessageContext.Default.CodeActionResultMessage
            )
        );
    }

    /// <summary>
    /// Answers the lightbulb's question about its candidate refactorings, one verdict per
    /// candidate in the order they were asked; empty when there was no answer.
    /// </summary>
    public void ShowRefactorings(int requestId, SurfaceRefactorVerdict[] verdicts)
    {
        ArgumentNullException.ThrowIfNull(verdicts);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new RefactoringsResultMessage("refactoringsResult", requestId, verdicts),
                EditorMessageContext.Default.RefactoringsResultMessage
            )
        );
    }

    /// <summary>Answers one rename request: what changed, or why nothing did.</summary>
    public void ShowRenamed(
        int requestId,
        string? oldName,
        string? newName,
        string[] modules,
        int replaced,
        string? refused
    )
    {
        ArgumentNullException.ThrowIfNull(modules);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new RenameResultMessage("renameResult", requestId, oldName, newName, modules, replaced, refused),
                EditorMessageContext.Default.RenameResultMessage
            )
        );
    }

    /// <summary>Answers one Introduce Parameter: what became one, or why nothing did.</summary>
    public void ShowParameterIntroduced(
        int requestId,
        string? parameter,
        string? declaredType,
        string? value,
        string? procedure,
        string[] modules,
        int callSites,
        string? refused
    )
    {
        ArgumentNullException.ThrowIfNull(modules);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new IntroduceParameterResultMessage(
                    "introduceParameterResult",
                    requestId,
                    parameter,
                    declaredType,
                    value,
                    procedure,
                    modules,
                    callSites,
                    refused
                ),
                EditorMessageContext.Default.IntroduceParameterResultMessage
            )
        );
    }

    /// <summary>Answers one Move to Module: what moved, or why nothing did.</summary>
    public void ShowMoved(
        int requestId,
        string? moved,
        string? from,
        string? to,
        string[] modules,
        int requalified,
        string? refused
    )
    {
        ArgumentNullException.ThrowIfNull(modules);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new MoveToModuleResultMessage(
                    "moveToModuleResult",
                    requestId,
                    moved,
                    from,
                    to,
                    modules,
                    requalified,
                    refused
                ),
                EditorMessageContext.Default.MoveToModuleResultMessage
            )
        );
    }

    /// <summary>Answers one Inline Variable: what went, or why nothing did.</summary>
    public void ShowVariableInlined(
        int requestId,
        string? variable,
        string? value,
        int replaced,
        string? module,
        string? refused
    )
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new InlineVariableResultMessage(
                    "inlineVariableResult",
                    requestId,
                    variable,
                    value,
                    replaced,
                    module,
                    refused
                ),
                EditorMessageContext.Default.InlineVariableResultMessage
            )
        );
    }

    /// <summary>Answers one Extract Variable: what was named, or why nothing was.</summary>
    public void ShowVariableExtracted(
        int requestId,
        string? variable,
        string? declaredType,
        bool isObject,
        string? expression,
        string? module,
        string? refused
    )
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ExtractVariableResultMessage(
                    "extractVariableResult",
                    requestId,
                    variable,
                    declaredType,
                    isObject,
                    expression,
                    module,
                    refused
                ),
                EditorMessageContext.Default.ExtractVariableResultMessage
            )
        );
    }

    /// <summary>Answers one Encapsulate Field: what became a property, or why nothing did.</summary>
    public void ShowEncapsulated(
        int requestId,
        string? field,
        string? backingField,
        string[] accessors,
        string? module,
        string? refused
    )
    {
        ArgumentNullException.ThrowIfNull(accessors);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new EncapsulateResultMessage(
                    "encapsulateResult",
                    requestId,
                    field,
                    backingField,
                    accessors,
                    module,
                    refused
                ),
                EditorMessageContext.Default.EncapsulateResultMessage
            )
        );
    }

    /// <summary>Answers one Implement Interface: what was written, or why nothing was.</summary>
    public void ShowImplemented(int requestId, string[] interfaces, string[] added, string? module, string? refused)
    {
        ArgumentNullException.ThrowIfNull(interfaces);
        ArgumentNullException.ThrowIfNull(added);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ImplementResultMessage("implementResult", requestId, interfaces, added, module, refused),
                EditorMessageContext.Default.ImplementResultMessage
            )
        );
    }

    /// <summary>Answers one Extract Method: what was made, or why nothing was.</summary>
    public void ShowExtracted(
        int requestId,
        string? procedure,
        string? from,
        string? signature,
        string? module,
        string? refused
    )
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ExtractResultMessage("extractResult", requestId, procedure, from, signature, module, refused),
                EditorMessageContext.Default.ExtractResultMessage
            )
        );
    }

    /// <summary>Answers one navigation request. Never held: the caret moves and the answer lapses.</summary>
    public void ShowLocations(int requestId, SurfaceLocation[] locations)
    {
        ArgumentNullException.ThrowIfNull(locations);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new NavigationResultMessage("navigationResult", requestId, locations),
                EditorMessageContext.Default.NavigationResultMessage
            )
        );
    }

    /// <summary>Answers one lens's count. Below zero is a count nobody could give.</summary>
    public void ShowReferenceCount(int requestId, int count)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ReferenceCountResultMessage("referenceCountResult", requestId, count),
                EditorMessageContext.Default.ReferenceCountResultMessage
            )
        );
    }

    /// <summary>Answers one colouring request. Failed keeps what the page already shows.</summary>
    public void ShowSemanticTokens(int requestId, SurfaceSemanticToken[] tokens, bool failed)
    {
        ArgumentNullException.ThrowIfNull(tokens);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SemanticTokensResultMessage("semanticTokensResult", requestId, tokens, failed),
                EditorMessageContext.Default.SemanticTokensResultMessage
            )
        );
    }

    /// <summary>
    /// Tells the tokenizer the project's words. Held for the page when it has not loaded yet,
    /// and replaced rather than queued when it has: only the latest lists describe the project.
    /// </summary>
    public void SetLanguageFacts(string[] types, string[] procedures)
    {
        ArgumentNullException.ThrowIfNull(types);
        ArgumentNullException.ThrowIfNull(procedures);

        Send(
            "setLanguageFacts",
            JsonSerializer.Serialize(
                new SetLanguageFactsMessage("setLanguageFacts", types, procedures),
                EditorMessageContext.Default.SetLanguageFactsMessage
            )
        );
    }

    /// <summary>Answers one outline request. Never held. Failed means "no answer", not "empty".</summary>
    public void ShowOutline(
        int requestId,
        SurfaceOutlineProcedure[] procedures,
        bool failed = false,
        SurfaceOutlineProcedure[]? symbols = null
    )
    {
        ArgumentNullException.ThrowIfNull(procedures);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new OutlineResultMessage("outlineResult", requestId, procedures, failed, symbols),
                EditorMessageContext.Default.OutlineResultMessage
            )
        );
    }

    /// <summary>Answers one code-objects request (#101). Never held. Failed means "no answer".</summary>
    public void ShowCodeObjects(int requestId, SurfaceCodeObject[] objects, bool failed = false)
    {
        ArgumentNullException.ThrowIfNull(objects);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new CodeObjectsResultMessage("codeObjectsResult", requestId, objects, failed),
                EditorMessageContext.Default.CodeObjectsResultMessage
            )
        );
    }

    /// <summary>The measured AutoSize back to whoever asked, nulls included: a control with no
    /// AutoSize has no natural size, and the page says so rather than resizing it to nothing.</summary>
    public void ShowDesignerAutoSize(int requestId, double? width, double? height)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new DesignerAutoSizeResultMessage("designerAutoSizeResult", requestId, width, height),
                EditorMessageContext.Default.DesignerAutoSizeResultMessage
            )
        );
    }

    /// <summary>Answers an import/export request with the service's own JSON, verbatim.</summary>
    /// <summary>Answers what the Changes pane asked, with the change log route's own JSON.</summary>
    public void ShowChangesResult(int requestId, string json)
    {
        ArgumentNullException.ThrowIfNull(json);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ChangesResultMessage("changesResult", requestId, json),
                EditorMessageContext.Default.ChangesResultMessage
            )
        );
    }

    /// <summary>Tells the pane the log has moved on. One integer; see ChangesStampMessage.</summary>
    public void ShowChangesStamp(int stamp)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ChangesStampMessage("changesStamp", stamp),
                EditorMessageContext.Default.ChangesStampMessage
            )
        );
    }

    /// <summary>Answers what the Source Control pane asked, with the scm route's own JSON.</summary>
    public void ShowScmResult(int requestId, string json)
    {
        ArgumentNullException.ThrowIfNull(json);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ScmResultMessage("scmResult", requestId, json),
                EditorMessageContext.Default.ScmResultMessage
            )
        );
    }

    /// <summary>Tells the pane the folder or the repository has moved on. See ScmStampMessage.</summary>
    public void ShowScmStamp(int stamp)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ScmStampMessage("scmStamp", stamp),
                EditorMessageContext.Default.ScmStampMessage
            )
        );
    }

    /// <summary>Answers a Power Query UI request with JSON from HandlePowerQueryOnHost.</summary>
    public void SendPowerQueryResult(int requestId, string json)
    {
        ArgumentNullException.ThrowIfNull(json);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new PowerQueryResultMessage("powerQueryResult", requestId, json),
                EditorMessageContext.Default.PowerQueryResultMessage
            )
        );
    }

    /// <summary>Notifies the page that workbook Power Queries changed.</summary>
    public void SendPowerQueryStamp(int stamp)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new PowerQueryStampMessage("powerQueryStamp", stamp),
                EditorMessageContext.Default.PowerQueryStampMessage
            )
        );
    }

    /// <summary>Asks an active Power Query code tab to flush its buffered formula to Excel before workbook save.</summary>
    public bool RequestPowerQueryApplySave(string queryName, string? project)
    {
        if (!_loaded)
        {
            return false;
        }

        Post(
            JsonSerializer.Serialize(
                new PowerQueryApplySaveMessage("powerQueryApplySave", queryName, project),
                EditorMessageContext.Default.PowerQueryApplySaveMessage
            )
        );
        return true;
    }

    /// <summary>The api door's state, back to the card that asked.</summary>
    public void ShowApiResult(int requestId, string json)
    {
        ArgumentNullException.ThrowIfNull(json);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ApiResultMessage("apiResult", requestId, json),
                EditorMessageContext.Default.ApiResultMessage
            )
        );
    }

    public void ShowSyncResult(int requestId, string json)
    {
        ArgumentNullException.ThrowIfNull(json);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SyncResultMessage("syncResult", requestId, json),
                EditorMessageContext.Default.SyncResultMessage
            )
        );
    }

    /// <summary>
    /// The dialog asking what an import or export would do, or asking for it to be done.
    /// </summary>
    public Action<int, IReadOnlyDictionary<string, string>, string>? SyncRequested { get; set; }

    /// <summary>Raised once, when the page has loaded and everything held for it has been sent.</summary>
    public Action? Ready { get; set; }

    /// <summary>
    /// True once the page is up. Consulted before covering native chrome the page replaces: a menu
    /// bar covered by a surface whose page never arrived is a menu bar the developer cannot reach.
    /// </summary>
    public bool IsReady => _loaded;

    /// <summary>
    /// Asked about each key the editor might own, before the document sees it. Return true to
    /// claim it.
    /// </summary>
    public Func<uint, bool>? KeyPressed { get; set; }

    /// <summary>
    /// Where the caret is in the surface, one-based.
    ///
    /// Kept here rather than pushed into the editor as it moves. The editor's own caret only has to
    /// agree at the moment something reads it, which is when a command runs, and moving it on every
    /// cursor movement would put an automation call on the path of every arrow key.
    /// </summary>
    public int CaretLine { get; private set; } = 1;

    /// <summary>Caret column in the surface, one-based.</summary>
    public int CaretColumn { get; private set; } = 1;

    /// <summary>Selection end line in the surface, one-based.</summary>
    public int CaretEndLine { get; private set; } = 1;

    /// <summary>Selection end column in the surface, one-based.</summary>
    public int CaretEndColumn { get; private set; } = 1;

    /// <summary>
    /// Creates the surface over the editor frame. Returns null when the editing bundle is not
    /// present, which is an ordinary state: the add-in works without it and shows the native pane.
    /// </summary>
    public static EditorSurface? Create(nint host, PixelRect bounds)
    {
        var directory = ShimModule.SharedDirectory;

        if (directory is null)
        {
            return null;
        }

        var root = WebViewPaths.EditorContentRoot(directory);

        if (!File.Exists(WebViewPaths.EditorEntryDocument(directory)))
        {
            Log.Info($"editor surface: no bundle at {root}, the native pane stays visible");
            return null;
        }

        var surface = new EditorSurface(host) { _overlay = OverlayWindow.Create(host, bounds) };

        if (surface._overlay is null)
        {
            return null;
        }

        surface._overlay.Resized += size => surface._browser?.SetBounds(size);
        surface._overlay.Elapsed = surface.FlushEdits;
        surface._overlay.Polled = () => surface.Polled?.Invoke();
        surface._overlay.SettleDue = () => surface.PlacementSettled?.Invoke();

        // Asked for the editing document, then left alone. Creating a browser is asynchronous in two
        // stages, so mapping the content root and navigating from here would run before the browser
        // exists and quietly do nothing. The surface performs both once it is ready.
        surface._browser = WebView2Surface.Start(surface._overlay.Handle, surface._overlay.ClientBounds());

        if (surface._browser is null)
        {
            surface._overlay.Dispose();
            return null;
        }

        surface._browser.DebugName = "editor";

        surface._browser.MessageReceived = surface.OnMessage;
        surface._browser.AcceleratorPressed = key => surface.KeyPressed?.Invoke(key) ?? false;
        surface._overlay.LoaderTicked = () => surface.LoadingPulse?.Invoke();
        surface._overlay.AnalysisDue = () =>
        {
            surface._changedSinceLiveAnalysis = false;
            surface.LiveAnalysisDue?.Invoke();
        };

        Log.Info($"editor surface: created, serving from {root}");
        return surface;
    }

    /// <summary>
    /// Raised on the host thread a few times a second while the loader is showing. The session
    /// re-asserts placement here, because the loading phase has no pane and therefore no window
    /// events, while the editor is still arranging itself underneath the loader.
    /// </summary>
    public Action? LoadingPulse { get; set; }

    /// <summary>True once the loader has been showing implausibly long; placement consults it.</summary>
    public bool IsLoaderStalled => _overlay?.LoaderStalled ?? false;

    /// <summary>Raised on the host thread when the typing has rested and the live text should be analysed.</summary>
    public Action? LiveAnalysisDue { get; set; }

    /// <summary>
    /// <summary>
    /// Raised on the host thread with each change to a document's text: (module, project, whole
    /// text or null, edits or null, the text's length once the edits apply). Whoever mirrors the
    /// text (the engine) listens here, and is told about EVERY change to the shadow, from the page
    /// or from the host, in the order the shadow took them: the mirror is exact only while that
    /// holds (#105, where a sync from the host replaced the shadow and the engine never heard).
    /// </summary>
    public Action<string, string?, string?, EngineTextEdit[]?, int?>? LiveTextPushed { get; set; }

    /// <summary>
    /// Whether the engine's copy of a module is this surface's to keep: true once the document's
    /// first edit sent it. A caller that changes the module from the host leaves the engine to the
    /// surface then, which tells it in order with everything else; otherwise the caller does.
    /// </summary>
    public bool Mirrors(string moduleName, string? project) =>
        _docs.TryGetValue(DocKey(moduleName, project), out var doc) && doc.Mirrored;

    /// <summary>The shadow takes a whole new text, and the engine's mirror with it when there is one.</summary>
    private void Replace(OpenDoc doc, string text)
    {
        doc.Text = text;

        if (doc.Mirrored)
        {
            LiveTextPushed?.Invoke(doc.Module, doc.Project, text, null, null);
        }
    }

    /// <summary>
    /// Sends the engine a document's whole text again, for a mirror that has gone missing: the
    /// engine drops one that an edit could not be applied to, and says so when asked to analyse.
    /// </summary>
    public void RepushLiveText(string moduleName, string? project)
    {
        if (_docs.TryGetValue(DocKey(moduleName, project), out var doc))
        {
            Log.Info(
                $"surface: {moduleName}'s mirror is missing in the engine; resending its {doc.Text.Length} character(s)"
            );
            doc.Mirrored = true;
            LiveTextPushed?.Invoke(doc.Module, doc.Project, doc.Text, null, null);
        }
    }

    /// <summary>
    /// Raised when a change event was plain typing confined to one line - no newline in it,
    /// every range on that line - with the 1-based line. This is what begins the hold that
    /// keeps fresh verdicts off the line still being typed.
    /// </summary>
    public Action<int>? LineTyped { get; set; }

    /// <summary>Raised on every caret update with the settled 1-based line, after the caret
    /// properties reflect it. This is what releases the hold.</summary>
    public Action<int>? CaretLineSettled { get; set; }

    /// <summary>The page asked to search: id, query, matchCase, wholeWord, regex, scope.</summary>
    public Action<int, string, bool, bool, bool, bool, string>? SearchRequested { get; set; }

    /// <summary>The page asked to replace across a scope: the search's shape plus the replacement and preserveCase flag.</summary>
    public Action<int, string, bool, bool, bool, bool, bool, string, string>? ReplaceAllRequested { get; set; }

    /// <summary>
    /// Answers a search, echoing its id; replaced counts a replace-all's edits, and invalid
    /// says the query was a pattern that does not parse.
    /// </summary>
    public void ShowSearchResults(
        int id,
        SurfaceSearchMatch[] matches,
        bool truncated,
        int replaced = 0,
        bool invalid = false
    )
    {
        ArgumentNullException.ThrowIfNull(matches);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SearchResultMessage("searchResult", id, matches, truncated, replaced, invalid),
                EditorMessageContext.Default.SearchResultMessage
            )
        );
    }

    /// <summary>Moves the surface over a pane, or hides it when there is nothing to cover.</summary>
    public void Follow(PixelRect bounds, bool visible)
    {
        var startedAt = Environment.TickCount64;

        // Growing gives the browser its new size BEFORE the window reaches it.
        //
        // The overlay grows in one call and the browser catches up in its own time, so for a
        // frame the strip between the old edge and the new one is the overlay's own ground -
        // a flat band at the right edge on every tick of a drag (the developer, 2026-08-06).
        // The window's paint handler already covers that strip deliberately, because what lies
        // under it is the old native editor and THAT bleeding through is worse. Painting it
        // sooner is not the answer; not exposing it is.
        //
        // A child may be larger than its parent - it is simply clipped - so sizing it first
        // means the parent grows into a child that already covers the new area. Only when
        // growing: shrinking the child first would expose the same band on the inside edge,
        // which is the same defect facing the other way.
        if (visible && _overlay is { } growing)
        {
            var current = growing.ClientBounds();

            if (bounds.Width > current.Width || bounds.Height > current.Height)
            {
                _browser?.SetBounds(new PixelRect(0, 0, bounds.Width, bounds.Height));
            }
        }

        _overlay?.Place(bounds, visible);
        var placedAt = Environment.TickCount64;

        // The browser's size normally rides the WM_SIZE the placement above produces; it is
        // asserted here as well, so a size message that never arrived - a raced resize storm -
        // cannot leave the page laid out for a width the window no longer has, with its right
        // edge (minimap, scrollbar) falling outside the visible surface (2026-08-05). The
        // browser side skips the call when nothing changed, so the assertion is free.
        if (_overlay is { } overlay)
        {
            _browser?.SetBounds(overlay.ClientBounds());
        }

        var doneAt = Environment.TickCount64;
        Diagnostics.PerfCounters.Follow(placedAt - startedAt, doneAt - placedAt, _browser is not null);
    }

    /// <summary>
    /// Punches holes in the surface where a native window must show through, in the frame's
    /// client space - one tenant today: the Object Browser. An empty set makes it whole.
    /// </summary>
    public void SetCutouts(ReadOnlySpan<PixelRect> holes) => _overlay?.SetCutouts(holes);

    /// <summary>Raised once, on the host thread, a quiet moment after the last armed frame
    /// event - when whoever owns placement runs its full pass once instead of per event.</summary>
    public Action? PlacementSettled { get; set; }

    /// <summary>Starts or restarts the settle debounce; each frame event pushes it out.</summary>
    public void ArmPlacementSettle(uint milliseconds) => _overlay?.StartSettleTimer(milliseconds);

    /// <summary>
    /// Puts keyboard focus back on the surface. Activating a native pane takes it, and a surface
    /// that does not have focus hears no keys: the shortcut that switched module would work once
    /// and then fall silent.
    /// </summary>
    public void Focus() => _browser?.Focus();

    /// <summary>
    /// Makes a module the active document, opening it live on the page if it is not already.
    ///
    /// A document already open keeps what it has: unwritten edits outrank the read that produced
    /// this call (the page's model is ahead of the module, not behind it), and a clean document
    /// whose module changed underneath adopts the new text as a sync - an in-place edit that
    /// keeps the model's undo stack and caret - never as a reload.
    /// </summary>
    public void Show(string moduleName, string? project, string text)
    {
        var key = DocKey(moduleName, project);
        _activeKey = key;

        if (!_docs.TryGetValue(key, out var doc))
        {
            doc = new OpenDoc
            {
                Module = moduleName,
                Project = project,
                Text = text
            };
            _docs[key] = doc;
            PostOpenDocument(doc);
            return;
        }

        if (doc.Unwritten)
        {
            return;
        }

        if (!string.Equals(doc.Text, text, StringComparison.Ordinal))
        {
            Replace(doc, text);
            PostSyncDocument(doc);
        }
    }

    /// <summary>
    /// Gives the page a module's text WITHOUT making it the active document.
    ///
    /// Show() is the only other way a document reaches the page, and it moves the active one,
    /// because it is what activating a pane calls. The page needs a third thing: text for a module
    /// it is going to draw but not go to - a definition it is peeking at, a reference it is
    /// listing. Peeking one and being taken there instead is exactly the bug this answers.
    ///
    /// A document the page already has is left alone. It may be ahead of the module (unwritten
    /// edits) and this is not a sync; it is a copy for something that had none.
    /// </summary>
    public void Publish(string moduleName, string? project, string text)
    {
        var key = DocKey(moduleName, project);

        if (_docs.ContainsKey(key))
        {
            return;
        }

        var doc = new OpenDoc
        {
            Module = moduleName,
            Project = project,
            Text = text
        };
        _docs[key] = doc;
        PostOpenDocument(doc);
    }

    private void PostOpenDocument(OpenDoc doc)
    {
        // Numbered even when it is not sent: the ready handler re-opens every document from this
        // table, and the page's edits are stamped with the number of the text it was given.
        doc.Seq++;

        if (!_loaded)
        {
            // Not queued: the ready handler re-opens every live document, which also covers a
            // page that reloaded mid-session and lost its models.
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new OpenDocumentMessage("openDocument", doc.Module, doc.Project, doc.Text, doc.Seq),
                EditorMessageContext.Default.OpenDocumentMessage
            )
        );
    }

    /// <summary>The markup answer, straight through: the page holds the document, not this side.</summary>
    public void PublishFormMarkup(
        string moduleName,
        string? project,
        string? markup,
        string? reason,
        Core.Forms.FormSpec? spec = null
    )
    {
        if (!_loaded)
        {
            FormDesignService.ClearLastWalk();
            return;
        }

        // The DTOs restate the spec rather than serializing Core's records straight: the wire
        // contract lives in EditorMessages beside every other message, and Core stays free of
        // page concerns. The display half - fonts, colours, real client areas - comes from
        // the SAME walk (FormDesignService leaves it beside the spec), so the canvas's
        // parity truths and the document describe one moment of the form.
        FormMarkupBox? form;
        FormMarkupControl[]? controls;

        try
        {
            var rows = FormDesignService.lastWalkRows;
            form = spec is null
                ? null
                : new FormMarkupBox(
                    spec.Caption,
                    spec.Width,
                    spec.Height,
                    FormDesignService.lastWalkFormBack is { } fb ? FormDesignService.OleColorToCss(fb) : null,
                    FormDesignService.lastWalkFormFore is { } ff ? FormDesignService.OleColorToCss(ff) : null,
                    FormDesignService.lastWalkFormInsideWidth,
                    FormDesignService.lastWalkFormInsideHeight,
                    Painted(FormDesignService.lastWalkFormPicture)
                );
            controls = spec is null ? null : [.. spec.Controls.Select(control =>
                    {
                        var row = rows?.FirstOrDefault(r => ReferenceEquals(r.Spec, control));
                        return new FormMarkupControl(control.Type, control.Name, control.Caption, control.Left, control.Top, control.Width, control.Height, control.Parent, row?.FontName, row?.FontSize, row?.FontBold, row?.FontItalic, row?.BackColor is { } bc ? FormDesignService.OleColorToCss(bc) : null, row?.ForeColor is { } fc ? FormDesignService.OleColorToCss(fc) : null, row?.InsideWidth, row?.InsideHeight, row?.Tabs is { Count: > 0 } tabs ? [.. tabs] : null, row?.TabIndex, Painted(row?.Picture), row?.TabStop);
                    })];
        }

        finally
        {
            FormDesignService.ClearLastWalk();
        }

        Post(
            JsonSerializer.Serialize(
                new FormMarkupMessage("formMarkup", moduleName, project, markup, reason, form, controls),
                EditorMessageContext.Default.FormMarkupMessage
            )
        );
    }

    /// <summary>The walk's picture as the wire's, which is the same record one layer out: the
    /// DTOs restate the walk rather than serialising it, for the reason above.</summary>
    private static FormMarkupPicture? Painted(FormDesignService.PictureFace? face) =>
        face is null
            ? null
            : new FormMarkupPicture(face.DataUri, face.SizeMode, face.Alignment, face.Tiling, face.Position);

    /// <summary>Asks the designer tab's view to apply its document and call back for the raw
    /// save - the designer's half of the host's Ctrl+S. With <paramref name="run"/> the callback
    /// asks for the form to be launched INSTEAD of the save, which is F5's half: Run never
    /// saves, it only needs the form to hold the document before it stands.</summary>
    public bool RequestDesignerApplySave(string moduleName, string? project, bool run = false)
    {
        if (!_loaded)
        {
            return false;
        }

        Post(
            JsonSerializer.Serialize(
                new DesignerApplySaveMessage("designerApplySave", moduleName, project, run),
                EditorMessageContext.Default.DesignerApplySaveMessage
            )
        );
        return true;
    }

    /// <summary>The squiggles for the markup tab's document as it stands - and the DRAFT the
    /// document describes when it parses, so the canvas can follow the typing.</summary>
    public void PublishFormMarkupLint(
        string moduleName,
        string? project,
        IReadOnlyList<Core.Forms.FormMarkupFinding> findings,
        Core.Forms.FormSpec? draft = null
    )
    {
        if (!_loaded)
        {
            return;
        }

        // Dialect fields only: the draft is TEXT, so no walk rides beside it - no fonts, no
        // client areas, no colours beyond the property lines it speaks. The page carries the
        // display extras over from the last applied projection by name, which keeps the
        // preview steady instead of flickering between dressed and bare.
        //
        // A CONTROL'S OWN SPOKEN COLOURS RIDE TOO, which they did not until 2026-08-17: the form's
        // did and a control's were dropped, so a colour the DOCUMENT spelled could never reach
        // the canvas while the document was dirty - the page had nothing to prefer over the last
        // applied projection, and dressed the draft in the old colour. Typing one showed nothing,
        // and so did the Properties panel once its edits became document edits.
        var draftForm = draft is null
            ? null
            : new FormMarkupBox(
                draft.Caption,
                draft.Width,
                draft.Height,
                DraftColour(draft.Properties, "BackColor"),
                DraftColour(draft.Properties, "ForeColor")
            );
        var draftControls = draft?.Controls
            .Select(
                control => new FormMarkupControl(
                    control.Type,
                    control.Name,
                    control.Caption,
                    control.Left,
                    control.Top,
                    control.Width,
                    control.Height,
                    control.Parent,
                    BackColor: DraftColour(control.Properties, "BackColor"),
                    ForeColor: DraftColour(control.Properties, "ForeColor")
                )
            )
            .ToArray();

        Post(
            JsonSerializer.Serialize(
                new FormMarkupLintMessage(
                    "formMarkupLint",
                    moduleName,
                    project,
                    [
                        .. findings.Select(
                            finding => new FormMarkupLintFinding(
                                finding.Line,
                                finding.Message,
                                finding.Severity == Core.Forms.FormMarkupSeverity.Error ? "error" : "warning"
                            )
                        )
                    ],
                    draftForm,
                    draftControls
                ),
                EditorMessageContext.Default.FormMarkupLintMessage
            )
        );
    }

    /// <summary>The markup language's vocabulary: what the tab's completions and hovers answer
    /// from. Sent once per session - measured from coclasses and type libraries that do not
    /// change while Excel is up - so no keystroke ever waits on a round trip.</summary>
    public void PublishFormMarkupVocabulary(FormMarkupKind[] kinds)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new FormMarkupVocabularyMessage("formMarkupVocabulary", kinds),
                EditorMessageContext.Default.FormMarkupVocabularyMessage
            )
        );
    }

    /// <summary>A colour property's value as CSS, when the draft speaks it - for a control's own
    /// property list as readily as for the form's, which is the point of taking the list.</summary>
    private static string? DraftColour(IReadOnlyList<Core.Forms.PropertySpec> properties, string name)
    {
        var line = properties.FirstOrDefault(p => string.Equals(p.Path, name, StringComparison.OrdinalIgnoreCase));
        return line is not null
            && int.TryParse(
                line.Value,
                System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture,
                out var ole
            )
            ? FormDesignService.OleColorToCss(ole)
            : null;
    }

    /// <summary>How an apply ended; the fresh formMarkup that follows carries the truth.</summary>
    public void PublishFormMarkupApplied(
        string moduleName,
        string? project,
        bool ok,
        IReadOnlyList<string> added,
        IReadOnlyList<string> removed,
        int set,
        string? refused
    )
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new FormMarkupAppliedMessage(
                    "formMarkupApplied",
                    moduleName,
                    project,
                    ok,
                    [.. added],
                    [.. removed],
                    set,
                    refused
                ),
                EditorMessageContext.Default.FormMarkupAppliedMessage
            )
        );
    }

    private void PostSyncDocument(OpenDoc doc)
    {
        // Numbered whether or not it is sent, for the same reason an open is.
        doc.Seq++;

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SyncDocumentMessage("syncDocument", doc.Module, doc.Project, doc.Text, doc.Seq),
                EditorMessageContext.Default.SyncDocumentMessage
            )
        );
    }

    /// <summary>
    /// Shows the VBE's rewrite of a write on the page, as the native editor shows a line the
    /// moment it is left: `x=1+2` as `x = 1 + 2`, a string closed, `1.0` as `1#`. Only rewrites
    /// that keep every line where it was - one line for one - and only while this side's copy is
    /// still the text that was written; the page then skips any line the caret is on or that has
    /// changed since. A rewrite that adds lines (the VBE completing a Sub header) is left alone:
    /// sending those back duplicated what was being typed.
    /// </summary>
    public void AdoptLines(string moduleName, string? project, string written, string stored)
    {
        if (!_docs.TryGetValue(DocKey(moduleName, project), out var doc))
        {
            return;
        }

        doc.LastWritten = written;
        doc.StoredLines = RewrittenLines(moduleName, written, stored);
        OfferStoredLines(doc);
    }

    /// <summary>
    /// Offers the VBE's rewrite again once the caret has left the line it was on: a write lands
    /// on a pause in typing, usually with the caret still on the line, and the page leaves that
    /// line alone until then.
    /// </summary>
    private void OfferStoredLinesOnLineLeave()
    {
        if (_activeKey is { } key && _docs.TryGetValue(key, out var doc))
        {
            OfferStoredLines(doc);
        }
    }

    private void OfferStoredLines(OpenDoc doc)
    {
        // By reference: the shadow is a new string after any edit, so the same object is proof
        // that nothing has been typed since the write - without comparing a large module.
        if (
            !_loaded
            || doc.StoredLines is not { Length: > 0 } lines
            || doc.Unwritten
            || !ReferenceEquals(doc.Text, doc.LastWritten)
        )
        {
            return;
        }

        Log.Info(
            $"surface: {doc.Module}: showing the VBE's rewrite of {lines.Length} line(s): "
                + string.Join(
                    "; ",
                    lines
                        .Take(4)
                        .Select(one => $"{one.Line}: '{one.Expected}' -> '{one.Text}'")
                )
        );
        Post(
            JsonSerializer.Serialize(
                new AdoptLinesMessage("adoptLines", doc.Module, doc.Project, doc.Seq, lines),
                EditorMessageContext.Default.AdoptLinesMessage
            )
        );
    }

    /// <summary>The lines the VBE rewrote one for one, or none when its rewrite moved lines.</summary>
    private static AdoptedLine[]? RewrittenLines(string moduleName, string written, string stored)
    {
        if (string.Equals(written, stored, StringComparison.Ordinal))
        {
            return null;
        }

        var before = written
            .Replace("\r\n", "\n")
            .Split('\n');
        var after = stored
            .Replace("\r\n", "\n")
            .Split('\n');

        // The VBE keeps an empty line after a final break that the page's text may not have.
        var count = Math.Min(before.Length, after.Length);

        if (
            Math.Abs(before.Length - after.Length) > 1
            || (before.Length != after.Length && (before.Length > count ? before[count] : after[count]).Length > 0)
        )
        {
            Log.Info(
                $"surface: {moduleName}: the VBE's rewrite moved lines ({before.Length} to {after.Length}); not shown"
            );
            return null;
        }

        var lines = new List<AdoptedLine>();

        for (var at = 0; at < count; at++)
        {
            if (string.Equals(before[at], after[at], StringComparison.Ordinal))
            {
                continue;
            }

            if (
                WithOurCasing(before[at], after[at]) is { } shown
                && !string.Equals(before[at], shown, StringComparison.Ordinal)
            )
            {
                lines.Add(new AdoptedLine(at + 1, before[at], shown));
            }
        }

        return lines.Count is > 0 and <= 200 ? [.. lines] : null;
    }

    [System.Text.RegularExpressions.GeneratedRegex(
        @"(?<![&\w])[A-Za-z_]\w*",
        System.Text.RegularExpressions.RegexOptions.CultureInvariant
    )]
    private static partial System.Text.RegularExpressions.Regex WordPattern();

    /// <summary>
    /// The VBE's line with the editor's spelling of each word kept. The VBE also recases an
    /// identifier to match the same name anywhere in the project - `Value` becomes `value` when a
    /// parameter somewhere is called that - while this editor recases to the declaration; showing
    /// the VBE's casing started a tug of war, each side rewriting the line the other just wrote,
    /// and every write cost the line its breakpoint (2026-10-13). So only the VBE's spacing and
    /// literals are taken: when both lines hold the same words, ignoring case, each word is spelt as
    /// the editor had it; when the words differ (`?` became `Print`, `endif` became `End If`), the
    /// VBE's line is taken as it is. Digits after `&` are a literal's, not a word's.
    /// </summary>
    private static string WithOurCasing(string written, string stored)
    {
        var word = WordPattern();
        var ours = word.Matches(written);
        var theirs = word.Matches(stored);

        if (ours.Count != theirs.Count)
        {
            return stored;
        }

        for (var at = 0; at < ours.Count; at++)
        {
            if (!string.Equals(ours[at].Value, theirs[at].Value, StringComparison.OrdinalIgnoreCase))
            {
                return stored;
            }
        }

        var shown = new System.Text.StringBuilder(stored);

        for (var at = theirs.Count - 1; at >= 0; at--)
        {
            shown
                .Remove(theirs[at].Index, theirs[at].Length)
                .Insert(theirs[at].Index, ours[at].Value);
        }

        return shown.ToString();
    }

    /// <summary>Asks the page for a document's whole text, the shadow having lost track of it.</summary>
    private void RequestPageText(OpenDoc doc, string why)
    {
        Log.Warn($"surface: {doc.Module}: {why}; asking the page for its text");

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ResendDocumentMessage("resendDocument", doc.Module, doc.Project),
                EditorMessageContext.Default.ResendDocumentMessage
            )
        );
    }

    /// <summary>
    /// Shows nothing: every pane is closed, and the workspace says so instead of showing the last
    /// module as if it were still open. Unwritten edits are flushed first, not dropped.
    /// </summary>
    public void Clear()
    {
        FlushEdits();
        _docs.Clear();
        _activeKey = null;

        // Squiggles held for a page that never arrived describe models that no longer exist.
        _lastMarkers.Clear();

        foreach (var kind in _sentByKind.Keys
            .Where(k => k.StartsWith("setDiagnostics:", StringComparison.Ordinal))
            .ToArray())
        {
            _sentByKind.Remove(kind);
        }

        foreach (var kind in _pendingOrder
            .Where(k => k.StartsWith("setDiagnostics:", StringComparison.Ordinal))
            .ToArray())
        {
            Drop(kind);
        }

        // Posted, never held: the empty document table already IS the cleared state, and the
        // ready handler re-opens from the table alone. A held clear replayed after ready's
        // re-opens would wrongly clear documents shown again since (the order a boot flushes
        // in is not the order a session said things in).
        if (_loaded)
        {
            Post(
                JsonSerializer.Serialize(
                    new ClearDocumentMessage("clearDocuments"),
                    EditorMessageContext.Default.ClearDocumentMessage
                )
            );
        }
    }

    /// <summary>
    /// Drops every document that is no longer in the editor's open list, flushing any unwritten
    /// edits first - a pane closed natively mid-debounce still gets its write. The page prunes
    /// its own models from the same open list, so no message is needed.
    /// </summary>
    public void PruneDocuments(IReadOnlyCollection<(string Module, string? Project)> open)
    {
        ArgumentNullException.ThrowIfNull(open);

        var keep = new HashSet<string>(open.Select(pair => DocKey(pair.Module, pair.Project)), StringComparer.Ordinal);

        // Removed from the table BEFORE any flush callback runs: a flush reaches WriteModule,
        // which republishes, which prunes again - and the re-entrant pass must see a table
        // without the closing documents, not a half-walked one.
        List<OpenDoc>? closing = null;

        foreach (var (key, doc) in _docs.ToArray())
        {
            if (keep.Contains(key))
            {
                continue;
            }

            _docs.Remove(key);
            var diagKind = DiagnosticsKind(doc.Module, doc.Project);
            _lastMarkers.Remove(diagKind);
            _sentByKind.Remove(diagKind);
            Drop(diagKind);

            if (_activeKey == key)
            {
                _activeKey = null;
            }

            if (_heldForLineLeave is { } heldClosing && heldClosing.DocKey == key)
            {
                _heldForLineLeave = null;
            }

            if (doc.Unwritten)
            {
                doc.Unwritten = false;
                (closing ??= []).Add(doc);
            }
        }

        foreach (var doc in closing ?? [])
        {
            TextChanged?.Invoke(doc.Module, doc.Project, doc.Text);
        }
    }

    /// <summary>
    /// Adopts the editor's version of a module without disturbing what the developer is doing.
    ///
    /// The editor is the text of record and it rewrites what it is given: it respells keywords and
    /// normalises spacing as it takes a module in. So the moment after an edit is written, the two
    /// disagree, and every later comparison would see a difference that is not the developer's.
    /// Adopting its version closes that immediately, at the one moment the difference is known to
    /// be the editor's doing and not an edit in flight.
    /// </summary>
    public bool Sync(string moduleName, string? project, string text, bool clearUnwritten = false)
    {
        ArgumentNullException.ThrowIfNull(text);

        var key = DocKey(moduleName, project);

        if (!_docs.TryGetValue(key, out var doc))
        {
            return false;
        }

        // A refused break-mode edit lives only in this model until Reset applies it. An
        // unrelated native refresh must not replace the developer's only copy. An explicit host
        // rewrite (POST module with clearUnwritten: true) deliberately supersedes the buffer, so
        // it clears Unwritten/WriteRefused and stops any pending deferred flush that would
        // otherwise overwrite the API write.
        if (clearUnwritten)
        {
            doc.Unwritten = false;
            doc.WriteRefused = false;

            if (_heldForLineLeave is { } heldSync && heldSync.DocKey == key)
            {
                _heldForLineLeave = null;
            }

            if (!_docs.Values.Any(other => other.Unwritten))
            {
                _overlay?.StopWriteTimer();
            }
        }

        else if (doc.WriteRefused)
        {
            if (doc.Mirrored)
            {
                LiveTextPushed?.Invoke(doc.Module, doc.Project, doc.Text, null, null);
            }

            return false;
        }

        Replace(doc, text);
        PostSyncDocument(doc);
        return true;
    }

    /// <summary>
    /// Tells the developer something briefly.
    ///
    /// For the cases where an action is legitimately declined and silence would read as a fault.
    /// Not held for a page that is not up: a notice about something that happened before the
    /// surface existed is not worth showing when it finally does.
    /// </summary>
    public void Notify(string text)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(text);

        if (!_loaded)
        {
            return;
        }

        Post(JsonSerializer.Serialize(new NoticeMessage("notice", text), EditorMessageContext.Default.NoticeMessage));
    }

    /// <summary>
    /// A notice that stays until it is taken away, for a condition rather than an event. Called
    /// with an empty text to take it away.
    ///
    /// The timed notice above cannot say "this is still happening": it clears after five seconds,
    /// which is either too early or too late for anything whose end it does not know about. The
    /// case that forced this is the engine, which takes about 3.4 seconds to come up from a cold
    /// start while the editor sits on screen looking finished and answering nothing (lesson 64).
    /// </summary>
    public void Hold(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new NoticeMessage("notice", text, Sticky: true),
                EditorMessageContext.Default.NoticeMessage
            )
        );
    }

    /// <summary>
    /// Runs one of the surface's own commands.
    ///
    /// Used for keys the host would otherwise take. A key claimed at the browser's accelerator hook
    /// never reaches the document, so the command the developer wanted has to be asked for
    /// explicitly rather than left to the page's own key handling.
    /// </summary>
    public void RunEditorCommand(string id)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(id);

        if (!_loaded)
        {
            Log.Info($"surface: command {id} dropped, the page is not up");
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new EditorCommandMessage("editorCommand", id),
                EditorMessageContext.Default.EditorCommandMessage
            )
        );
    }

    /// <summary>
    /// Answers a menu request with the items the editor holds right now.
    ///
    /// Never held: a reply only exists because the page asked, so the page is up, and a menu's
    /// contents are true at the moment they are read. Replaying them later would drop a menu down
    /// that nobody has open.
    /// </summary>
    public void ShowMenu(int[] path, SurfaceMenuItem[] items)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(items);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetMenuMessage("setMenu", path, items),
                EditorMessageContext.Default.SetMenuMessage
            )
        );
    }

    /// <summary>The chrome state last sent, so a placement pass repeating it costs nothing.</summary>
    private bool? _chromeSent;

    /// <summary>Shows or withdraws the surface's own menu bar.</summary>
    public void SetChrome(bool menuBar)
    {
        // Placement re-derives on every resize tick and almost never changes this; a message
        // per tick is a cross-process hop the page answers by doing nothing.
        if (_chromeSent == menuBar)
        {
            return;
        }

        _chromeSent = menuBar;

        Send(
            "setChrome",
            JsonSerializer.Serialize(
                new SetChromeMessage("setChrome", menuBar),
                EditorMessageContext.Default.SetChromeMessage
            )
        );
    }

    /// <summary>Tells the Immediate panel whether the floating native Immediate window is open (#464).</summary>
    public void SetNativeImmediateOpen(bool open) =>
        Send(
            "setNativeImmediate",
            JsonSerializer.Serialize(
                new SetNativeImmediateMessage("setNativeImmediate", open),
                EditorMessageContext.Default.SetNativeImmediateMessage
            )
        );

    /// <summary>Drives internal XLIDE drag-and-drop after an external OLE drag re-enters the editor window.</summary>
    public void ResumeDocumentDrag(
        string phase,
        string module,
        string? project,
        int? line,
        string? member,
        int? kind,
        bool isProjectMap,
        double clientX,
        double clientY
    ) =>
        Send(
            "resumeDocumentDrag",
            JsonSerializer.Serialize(
                new ResumeDocumentDragMessage(
                    "resumeDocumentDrag",
                    phase,
                    module,
                    project,
                    line,
                    member,
                    kind,
                    isProjectMap,
                    clientX,
                    clientY
                ),
                EditorMessageContext.Default.ResumeDocumentDragMessage
            )
        );

    /// <summary>
    /// Tells the surface where this library is loaded from, so its About dialog can say whether it
    /// is the installed build or one published straight out of the repository.
    /// </summary>
    public void ShowInstallPath(string? path) =>
        Send(
            "setInstallPath",
            JsonSerializer.Serialize(
                new SetInstallPathMessage("setInstallPath", path),
                EditorMessageContext.Default.SetInstallPathMessage
            )
        );

    /// <summary>
    /// Tells the surface where the self-updater stands. `open` asks the page to put its dialog
    /// up: an automatic check that found a newer release, any outcome of a check the developer
    /// asked for by hand, or a step that failed. Progress while the dialog already stands rides
    /// with it false.
    /// </summary>
    public void ShowUpdate(Updates.UpdateStateReply state, bool open)
    {
        ArgumentNullException.ThrowIfNull(state);

        Send(
            "setUpdate",
            JsonSerializer.Serialize(
                new Updates.SetUpdateMessage("setUpdate", open, state),
                EditorMessageContext.Default.SetUpdateMessage
            )
        );
    }

    /// <summary>Tells the surface what this machine's system colours are, for the colour
    /// picker's System half. Sent with the install path, at load, for the same reason: it is a
    /// fact about the machine that the page cannot ask for itself.</summary>
    public void ShowSystemColours() =>
        Send(
            "setSystemColours",
            JsonSerializer.Serialize(
                new SetSystemColoursMessage(
                    "setSystemColours",
                    [.. SystemColours.All.Select(one => new SystemColourEntry(one.Name, one.Value, one.Css))]
                ),
                EditorMessageContext.Default.SetSystemColoursMessage
            )
        );

    /// <summary>Replaces the properties panel's contents with the selected component's properties.</summary>
    public void ShowProperties(string component, string kind, SurfacePropertyEntry[] properties)
    {
        ArgumentNullException.ThrowIfNull(component);
        ArgumentNullException.ThrowIfNull(kind);
        ArgumentNullException.ThrowIfNull(properties);

        Send(
            "setProperties",
            JsonSerializer.Serialize(
                new SetPropertiesMessage("setProperties", component, kind, properties),
                EditorMessageContext.Default.SetPropertiesMessage
            )
        );
    }

    /// <summary>Adds a line to the Immediate panel's output.</summary>
    public void ShowImmediateResult(string text, bool failed)
    {
        ArgumentNullException.ThrowIfNull(text);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ImmediateResultMessage("immediateResult", text, failed),
                EditorMessageContext.Default.ImmediateResultMessage
            )
        );
    }

    /// <summary>True when any open document holds typing that has not reached its module.</summary>
    public bool HasUnwrittenEdits => _docs.Values.Any(doc => doc.Unwritten);

    /// <summary>The active document's text, or null when nothing is shown.</summary>
    public string? Text => ActiveDoc?.Text;

    /// <summary>A document's text as the surface holds it, or null when it is not open.</summary>
    public string? TextOf(string moduleName, string? project) => TextOf(moduleName, project, out _, out _);

    /// <summary>
    /// A document's text as the surface holds it, plus its owning project display name. When
    /// <paramref name="project"/> is null, prefers the active document if it matches
    /// <paramref name="moduleName"/>, otherwise returns the unique open document with that name.
    /// </summary>
    public string? TextOf(string moduleName, string? project, out string? resolvedProject) =>
        TextOf(moduleName, project, out resolvedProject, out _);

    /// <summary>
    /// Overload that also reports <paramref name="ambiguous"/> when <paramref name="project"/>
    /// is null and multiple non-active open documents share <paramref name="moduleName"/>.
    /// </summary>
    public string? TextOf(string moduleName, string? project, out string? resolvedProject, out bool ambiguous)
    {
        ambiguous = false;

        if (project is not null)
        {
            if (_docs.TryGetValue(DocKey(moduleName, project), out var exact))
            {
                resolvedProject = exact.Project;
                return exact.Text;
            }

            resolvedProject = null;
            return null;
        }

        if (ActiveDoc is { } active && string.Equals(active.Module, moduleName, StringComparison.OrdinalIgnoreCase))
        {
            resolvedProject = active.Project;
            return active.Text;
        }

        OpenDoc? match = null;

        foreach (var doc in _docs.Values)
        {
            if (!string.Equals(doc.Module, moduleName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (match is not null)
            {
                resolvedProject = null;
                ambiguous = true;
                return null;
            }

            match = doc;
        }

        resolvedProject = match?.Project;
        return match?.Text;
    }

    /// <summary>True when this one document holds typing that has not reached its module.</summary>
    public bool HasUnwritten(string moduleName, string? project) =>
        _docs.TryGetValue(DocKey(moduleName, project), out var doc) && doc.Unwritten;

    /// <summary>
    /// Every document this surface holds text for, with enough to tell them apart.
    ///
    /// Which modules have TEXT and which merely have tabs are different lists - text arrives when
    /// a module is activated, a tab exists because its pane does - and two defects came from
    /// nothing ever showing the difference (2026-08-07).
    /// </summary>
    public IReadOnlyList<(string Module, string? Project, int Lines, bool Unwritten, bool Active)> DocumentTable =>
    [
        .. _docs.Select(
            entry => (
                entry.Value.Module,
                entry.Value.Project,
                entry.Value.Text.Length == 0
                    ? 0
                    : entry.Value.Text
                        .AsSpan()
                        .Count('\n')
                        + 1,
                entry.Value.Unwritten,
                entry.Key == _activeKey
            )
        )
    ];

    /// <summary>Every open document, as (module, workbook display name) pairs.</summary>
    public IReadOnlyList<(string Module, string? Project)> OpenDocuments =>
    [
        .. _docs.Values.Select(doc => (doc.Module, doc.Project))
    ];

    private static string DiagnosticsKind(string moduleName, string? project) =>
        $"setDiagnostics:{(project ?? string.Empty).ToLowerInvariant()}/{moduleName.ToLowerInvariant()}";

    /// <summary>Replaces the squiggles shown on one open document's model. Returns true when a message was sent.</summary>
    public bool ShowDiagnostics(string moduleName, string? project, EditorMarker[] markers)
    {
        ArgumentNullException.ThrowIfNull(markers);

        // Keyed per document rather than one held slot: with several models live, the newest
        // set for one module must not evict the newest set for another.
        var docKind = DiagnosticsKind(moduleName, project);

        if (
            _lastMarkers.TryGetValue(docKind, out var had)
            && had
                .AsSpan()
                .SequenceEqual(markers.AsSpan())
        )
        {
            return false;
        }

        _lastMarkers[docKind] = markers;
        SendIfChanged(
            docKind,
            JsonSerializer.Serialize(
                new SetDiagnosticsMessage("setDiagnostics", moduleName, project, markers),
                EditorMessageContext.Default.SetDiagnosticsMessage
            )
        );
        return true;
    }

    /// <summary>
    /// Tells the page that an analysis pass re-seeded at least one project even though every open
    /// document's markers were unchanged, so cross-module CodeLens counts and semantic caches refresh.
    /// </summary>
    public void NotifyAnalysisMoved()
    {
        if (!_loaded)
        {
            return;
        }

        Post("{\"type\":\"analysisMoved\"}");
    }

    /// <summary>
    /// The settings as last sent to the page, which is the closest thing this side has to the
    /// file's contents. A change message that omits a field means "leave that one alone", and
    /// without somewhere to leave it alone TO, the only available answer was the shipped default -
    /// so an omitted field did not fail to change a setting, it reset one.
    /// </summary>
    private ProductSettings _settingsAsSent = new();

    /// <summary>Answers a `referenceMap` request from the page (#494).</summary>
    public void SendReferenceMap(int requestId, ReferenceMapResult? map, string? error = null) =>
        Send(
            "referenceMapResult",
            JsonSerializer.Serialize(
                new ReferenceMapResultMessage("referenceMapResult", requestId, map, error),
                EditorMessageContext.Default.ReferenceMapResultMessage
            )
        );

    /// <summary>Sends the developer's settings, for the page's dialog and typing behaviour.</summary>
    public void ShowSettings(
        ProductSettings settings,
        string detectedLanguage = "en-US",
        bool suppressLanguageWelcome = false
    )
    {
        ArgumentNullException.ThrowIfNull(settings);

        _settingsAsSent = settings;

        Send(
            "setSettings",
            JsonSerializer.Serialize(
                new SetSettingsMessage(
                    "setSettings",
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
                    settings.Minimap,
                    settings.IgnoredProjects?.ToArray() ?? [],
                    settings.OutlineAutoExpand,
                    settings.Language,
                    settings.LanguageWelcomeDismissed,
                    detectedLanguage,
                    suppressLanguageWelcome,
                    settings.EditorFontFamily,
                    SystemFonts.InstalledMonospace(),
                    settings.ToolbarPinnedCommands?.ToArray() ?? [],
                    settings.EditorKeybindings ?? [with(StringComparer.Ordinal)],
                    settings.IndentGuideStyle,
                    settings.ExplorerHideProblemBadges,
                    settings.ExplorerPinPersonalToBottom,
                    settings.EditorHideTabProblemBadges,
                    settings.ImmediateFreeEditMode,
                    settings.SmartEnterOmitNextVariable,
                    settings.SmartEnterAutoOnErrorGoto0,
                    settings.AutoAlignAsKeywords,
                    settings.CustomThemes ?? [with(StringComparer.Ordinal)]
                ),
                EditorMessageContext.Default.SetSettingsMessage
            )
        );
    }

    public void ShowUiState(Dictionary<string, string> values, bool preferShared) =>
        Send(
            "setUiState",
            JsonSerializer.Serialize(
                new SetUiStateMessage("setUiState", values, preferShared),
                EditorMessageContext.Default.SetUiStateMessage
            )
        );

    /// <summary>Replaces the tab strip: every module the editor has open, and which one is shown.
    /// Faces runs parallel to modules when any tab is not a code pane (a form's designer tab).</summary>
    public void ShowModules(
        string[] modules,
        string?[] projects,
        string? active,
        string? activeProject,
        bool[]? dirty = null,
        string?[]? faces = null,
        string? activeFace = null
    )
    {
        ArgumentNullException.ThrowIfNull(modules);
        ArgumentNullException.ThrowIfNull(projects);

        _modulesRevision++;
        Send(
            "setModules",
            JsonSerializer.Serialize(
                new SetModulesMessage(
                    "setModules",
                    modules,
                    projects,
                    active,
                    activeProject,
                    dirty,
                    faces,
                    activeFace,
                    _modulesRevision
                ),
                EditorMessageContext.Default.SetModulesMessage
            )
        );
    }

    /// <summary>
    /// How many tab lists have been sent. Host thread only, like every send. The page answers a
    /// list with an activation of its own in two cases, and says which list it was answering; an
    /// answer to a list that has since been replaced is not honoured.
    /// </summary>
    private long _modulesRevision;

    /// <summary>Replaces the project explorer's contents.</summary>
    public void ShowProjects(SurfaceProject[] projects)
    {
        ArgumentNullException.ThrowIfNull(projects);

        Send(
            "setProjects",
            JsonSerializer.Serialize(
                new SetProjectsMessage("setProjects", projects, Engine.HostApp.Name),
                EditorMessageContext.Default.SetProjectsMessage
            )
        );
    }

    /// <summary>The Tests pane's whole picture, replacing whatever it held.</summary>
    public void ShowTests(SetTestsMessage message)
    {
        ArgumentNullException.ThrowIfNull(message);

        Send("setTests", JsonSerializer.Serialize(message, EditorMessageContext.Default.SetTestsMessage));
    }

    /// <summary>The Tags pane's whole picture, replacing whatever it held.</summary>
    public void ShowTags(SetTagsMessage message)
    {
        ArgumentNullException.ThrowIfNull(message);

        Send("setTags", JsonSerializer.Serialize(message, EditorMessageContext.Default.SetTagsMessage));
    }

    /// <summary>
    /// Marks the line execution is stopped on, or clears the mark.
    ///
    /// Not held for a page that is still loading: where execution was stopped seconds ago is not
    /// where it is stopped now, and a stale arrow is worse than none.
    /// </summary>
    public void ShowCurrentLine(int? line)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetCurrentLineMessage("setCurrentLine", line),
                EditorMessageContext.Default.SetCurrentLineMessage
            )
        );
    }

    /// <summary>
    /// Replaces what the Locals panel shows. Stopped false is the idle state; stopped true with
    /// no rows is a break whose variables cannot be read, shown honestly as an empty break.
    /// Not held for a loading page for the same reason as the current line: stale variables are
    /// worse than none.
    /// </summary>
    public void ShowLocals(bool stopped, string? context, SurfaceLocalRow[] rows)
    {
        ArgumentNullException.ThrowIfNull(rows);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetLocalsMessage("setLocals", stopped, context, rows),
                EditorMessageContext.Default.SetLocalsMessage
            )
        );
    }

    /// <summary>Which debug mode the editor is in; held so a late page still learns it.</summary>
    public void ShowDebugMode(string mode) =>
        Send(
            "setDebugState",
            JsonSerializer.Serialize(
                new SetDebugStateMessage("setDebugState", mode),
                EditorMessageContext.Default.SetDebugStateMessage
            )
        );

    /// <summary>Replaces the Watch panel's rows; not stopped clears it to its idle text.</summary>
    public void ShowWatches(bool stopped, SurfaceWatchRow[] rows)
    {
        ArgumentNullException.ThrowIfNull(rows);

        Send(
            "setWatches",
            JsonSerializer.Serialize(
                new SetWatchesMessage("setWatches", stopped, rows),
                EditorMessageContext.Default.SetWatchesMessage
            )
        );
    }

    /// <summary>
    /// Asks the developer what to do about a module's unsaved changes before its tab closes.
    /// Not held: the request answers a close the page just asked for, so the page is there.
    /// </summary>
    public void ConfirmClose(string module, string? project)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new ConfirmCloseMessage("confirmClose", module, project),
                EditorMessageContext.Default.ConfirmCloseMessage
            )
        );
    }

    /// <summary>Offers Reset when a structural edit cannot be applied to the paused frame.</summary>
    public void ConfirmBreakEdit(string module, string? project)
    {
        if (!_loaded) return;

        Post(
            JsonSerializer.Serialize(
                new ConfirmBreakEditMessage("confirmBreakEdit", module, project),
                EditorMessageContext.Default.ConfirmBreakEditMessage
            )
        );
    }

    /// <summary>Replaces the breakpoints shown on the module currently displayed.</summary>
    public void ShowBreakpoints(int[] lines)
    {
        ArgumentNullException.ThrowIfNull(lines);

        Send(
            "setBreakpoints",
            JsonSerializer.Serialize(
                new SetBreakpointsMessage("setBreakpoints", lines),
                EditorMessageContext.Default.SetBreakpointsMessage
            )
        );
    }

    /// <summary>Raised on every tick of the poll timer, on the host thread.</summary>
    public Action? Polled { get; set; }

    /// <summary>Starts or stops the poll timer, which is how execution state is watched.</summary>
    public void Poll(uint milliseconds)
    {
        if (milliseconds == 0)
        {
            _overlay?.StopPollTimer();
        }

        else
        {
            _overlay?.StartPollTimer(milliseconds);
        }
    }

    /// <summary>Raised when the developer clicks the glyph margin to toggle a breakpoint.</summary>
    public Action<int>? BreakpointToggleRequested { get; set; }

    /// <summary>Replaces the panel's contents, across every module.</summary>
    public void ShowFindings(SurfaceFinding[] findings)
    {
        ArgumentNullException.ThrowIfNull(findings);

        // COMPARED BEFORE IT IS BUILT. Serialising and then finding the page already has it
        // still pays for the serialising, and that is the expensive half here: one malformed
        // End Function in a 7,200-procedure module is 7,199 findings and 1,490 KB of JSON, built
        // on the host thread on every activation and every pass. Switching tabs with that
        // standing cost 415-1044ms a time and stalled Excel's message pump for as long as 424ms
        // - which is what Windows calls not responding (measured 2026-08-21).
        //
        // The records compare by value, so this is a walk of what is already in hand.
        if (
            _lastFindings is { } was
            && was
                .AsSpan()
                .SequenceEqual(findings.AsSpan())
        )
        {
            return;
        }

        _lastFindings = findings;
        SendIfChanged(
            "setFindings",
            JsonSerializer.Serialize(
                new SetFindingsMessage("setFindings", findings),
                EditorMessageContext.Default.SetFindingsMessage
            )
        );
    }

    /// <summary>The findings the page was last given, so an unchanged set is never rebuilt.</summary>
    private SurfaceFinding[]? _lastFindings;

    /// <summary>The squiggles each document was last given, for the same reason.</summary>
    private readonly Dictionary<string, EditorMarker[]> _lastMarkers = [with(StringComparer.Ordinal)];

    /// <summary>
    /// Scrolls a one-based line into view. Not held: where the developer wanted to be some seconds
    /// before the page existed is not where they want to be now.
    /// </summary>
    public void Reveal(int line)
    {
        if (!_loaded || line < 1)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new RevealLineMessage("revealLine", line),
                EditorMessageContext.Default.RevealLineMessage
            )
        );
    }

    /// <summary>Puts the caret on a line and reveals it. See SetCaretMessage for why both.</summary>
    public void SetCaret(int line, int column)
    {
        if (!_loaded || line < 1)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetCaretMessage("setCaret", line, Math.Max(1, column)),
                EditorMessageContext.Default.SetCaretMessage
            )
        );
    }

    /// <summary>
    /// Selects a span in a module, caret at its end, once that module is the one showing: what a
    /// compile error points at. The page activates documents on its own time, so the landing is
    /// named with its module and waits for it rather than hitting whichever editor is active.
    /// </summary>
    public void Select(string module, string? project, int line, int column, int endLine, int endColumn)
    {
        if (!_loaded || line < 1 || endLine < line)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetCaretMessage(
                    "setCaret",
                    line,
                    Math.Max(1, column),
                    endLine,
                    Math.Max(1, endColumn),
                    module,
                    project
                ),
                EditorMessageContext.Default.SetCaretMessage
            )
        );
    }

    /// <summary>
    /// Writes the developer's edits back to the module now, if there are any.
    ///
    /// Called before anything that reads the module: running, stepping, switching module, or
    /// shutting down. Without it the host compiles and runs the text as it was before the developer
    /// started typing, which looks like an editor that does not save.
    /// </summary>
    public void FlushEdits()
    {
        _overlay?.StopWriteTimer();
        _heldForLineLeave = null;

        // Flags drop before the callbacks run: a flush reaches WriteModule and republishes,
        // and the re-entrant pass must find nothing left to flush.
        List<OpenDoc>? unwritten = null;

        foreach (var doc in _docs.Values)
        {
            if (doc.Unwritten)
            {
                doc.Unwritten = false;
                doc.WriteRefused = false;
                (unwritten ??= []).Add(doc);
            }
        }

        foreach (var doc in unwritten ?? [])
        {
            TextChanged?.Invoke(doc.Module, doc.Project, doc.Text);
        }
    }

    /// <summary>A host refusal leaves the page ahead of the native module; retain its text for
    /// tab switches and retry after an explicit Reset.</summary>
    public void RetainRefusedEdit(string moduleName, string? project)
    {
        if (_docs.TryGetValue(DocKey(moduleName, project), out var doc))
        {
            doc.Unwritten = true;
            doc.WriteRefused = true;
        }
    }

    public bool HasRefusedEdits => _docs.Values.Any(doc => doc.WriteRefused);

    /// <summary>
    /// Forgets one document's unwritten edits instead of writing them. For the moment the
    /// developer has chosen to discard: the module is about to be put back to its saved text,
    /// and the debounced write of the abandoned text must not land on top of it. Only this
    /// document forgets - a sibling tab's pending edits are not the developer's answer here.
    /// </summary>
    public void DiscardEdits(string moduleName, string? project)
    {
        var key = DocKey(moduleName, project);

        if (_docs.TryGetValue(key, out var doc))
        {
            doc.Unwritten = false;
            doc.WriteRefused = false;
        }

        if (_heldForLineLeave is { } heldDiscard && heldDiscard.DocKey == key)
        {
            _heldForLineLeave = null;
        }

        // The write timer stays armed if some other document still owes a write.
        if (!_docs.Values.Any(other => other.Unwritten))
        {
            _overlay?.StopWriteTimer();
        }
    }

    /// <summary>
    /// Re-keys the surface's per-document state after a component rename so the immediately
    /// following Sync(newName, ...) hits the open document instead of missing on the old name.
    /// </summary>
    public void AdoptRename(string oldName, string newName, string? project)
    {
        var oldKey = DocKey(oldName, project);
        var newKey = DocKey(newName, project);

        if (string.Equals(oldKey, newKey, StringComparison.OrdinalIgnoreCase))
        {
            if (_docs.TryGetValue(oldKey, out var same))
            {
                same.Module = newName;
                PostOpenDocument(same);
            }

            return;
        }

        if (_heldForLineLeave is { } heldRename && heldRename.DocKey == oldKey)
        {
            _heldForLineLeave = (newKey, heldRename.CaretLine);
        }

        var wasActive = _activeKey == oldKey;

        if (_docs.Remove(oldKey, out var doc))
        {
            doc.Module = newName;
            _docs[newKey] = doc;

            if (wasActive)
            {
                _activeKey = newKey;
            }

            PostOpenDocument(doc);
        }

        else if (wasActive)
        {
            _activeKey = newKey;
        }

        var oldDiag = DiagnosticsKind(oldName, project);
        var newDiag = DiagnosticsKind(newName, project);

        if (_lastMarkers.Remove(oldDiag, out var markers))
        {
            _lastMarkers[newDiag] = markers;
        }

        _sentByKind.Remove(oldDiag);
        Drop(oldDiag);
    }

    /// <summary>
    /// What was last sent under each kind, for the messages that are pure STATE - the findings
    /// list and a document's squiggles. The same set twice says nothing to the page and costs
    /// the machine everything: one broken `End Function` in a 7,200-procedure module has the
    /// analyzer report every later procedure as declared inside one, and each pass then pushed
    /// 1,490 KB of identical findings across the bridge for the page to parse and rebuild
    /// 36,005 nodes from, at 182ms of layout a time (measured 2026-08-21).
    /// </summary>
    private readonly Dictionary<string, string> _sentByKind = [with(StringComparer.Ordinal)];

    /// <summary>
    /// Sends a state message unless the page already has exactly this one. Only for messages
    /// whose meaning is "here is the whole state now" - never for anything that ACTS, where
    /// sending the same thing twice is two of something rather than one.
    /// </summary>
    private void SendIfChanged(string kind, string json)
    {
        if (_sentByKind.TryGetValue(kind, out var was) && was == json)
        {
            return;
        }

        _sentByKind[kind] = json;
        Send(kind, json);
    }

    /// <summary>Sends a message, or holds it until the page is ready for it.</summary>
    private void Send(string kind, string json)
    {
        if (_loaded)
        {
            Post(json);
            return;
        }

        Log.Verbose($"page <- {kind} held for a page that is not ready, {json.Length} chars");

        if (!_pending.ContainsKey(kind))
        {
            _pendingOrder.Add(kind);
        }

        _pending[kind] = json;
    }

    private void Drop(string kind)
    {
        if (_pending.Remove(kind))
        {
            _pendingOrder.Remove(kind);
        }
    }

    private void Flush()
    {
        foreach (var kind in _pendingOrder)
        {
            Post(_pending[kind]);
        }

        _pendingOrder.Clear();
        _pending.Clear();
    }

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
                            editorKeybindings = [with(StringComparer.Ordinal)];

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
                        var explorerPinPersonalToBottom = document.RootElement.TryGetProperty(
                            "explorerPinPersonalToBottom",
                            out var pinPersonalValue
                        )
                            && pinPersonalValue.ValueKind is JsonValueKind.True or JsonValueKind.False
                            ? pinPersonalValue.GetBoolean()
                            : held.ExplorerPinPersonalToBottom;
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
