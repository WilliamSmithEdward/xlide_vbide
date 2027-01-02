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
        public string? Project { get; set; }
        public required string Text { get; set; }
        public string? NativeBaseline { get; set; }
        public bool Unwritten { get; set; }
        public bool DeferredInBreak { get; set; }
        public bool ClosedWhileDeferred { get; set; }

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
    private readonly Dictionary<string, OpenDoc> _docs = new(StringComparer.Ordinal);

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

    /// <summary>
    /// Fast check (zero COM) asked on every keystroke whether native writeback should be deferred
    /// while VBA is paused in Break Mode (#607).
    /// </summary>
    public Func<bool>? DefersWriteInBreakMode { get; set; }

    /// <summary>
    /// Authoritative check asked on passive flushes so a write timer armed moments before hitting
    /// a breakpoint never writes or prompts during Break Mode (#607).
    /// </summary>
    public Func<bool>? IsHostInBreakMode { get; set; }

    /// <summary>
    /// Raised when a document enters or leaves break-deferred dirty state (first deferred edit,
    /// Undo back to the native baseline, or host-staged deferred edit) so tab dirty dots and
    /// mapped debug markers refresh immediately without per-keystroke COM work (#607).
    /// </summary>
    public Action? DeferredEditStateChanged { get; set; }

    /// <summary>
    /// Raised when the page applies a VBE-adopted line rewrite (<c>adoptLines</c>) that already
    /// matches the committed native module, so clean saved baselines update without re-writing
    /// or re-dirtying the workbook (#658).
    /// </summary>
    public Action<string, string?, string, string>? AdoptedTextSynced { get; set; }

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
    private SetCaretMessage? _pendingSelectBeforeLoad;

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

    /// <summary>Raised when the developer wants to be taken to a place, with the workbook and
    /// optional exclusive end column when the asker knows them.</summary>
    public Action<string, int, int, string?, int?>? NavigateRequested { get; set; }

    /// <summary>Raised when the developer chooses a command the editor owns.</summary>
    /// <summary>
    /// A command the host runs, and the file it is about when it is about one - a dialog
    /// raised from a workbook's row in the tree names that workbook.
    /// </summary>
    public Action<string, string?>? CommandRequested { get; set; }

    /// <summary>Raised when the developer enters a line in the Immediate panel.</summary>
    public Action<string>? EvaluateRequested { get; set; }

    /// <summary>Raised when the developer edits a variable value inline in the Locals panel during Break Mode (#549).</summary>
    public Action<int, string, string>? SetLocalValueRequested { get; set; }

    /// <summary>Raised when the developer confirms the Break-Mode edit Reset dialog (#607): (followUp, closeModule, closeProject).</summary>
    public Action<string?, string?, string?>? BreakEditApplyRequested { get; set; }

    /// <summary>Raised when the developer clicks the status-bar Break-Mode Reset badge to review pending edits (#607).</summary>
    public Action? BreakEditReviewRequested { get; set; }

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

    /// <summary>Raised when the developer clicks a frame in the Call Stack pane in full-chain mode (#560).</summary>
    public Action<int>? CallStackFrameSelected { get; set; }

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
    /// (requestId, offset, wantsReferences, includeDeclaration, excludeReturnAssignments,
    /// moduleName or null, workbook or null). A named module is the one asked about, whichever
    /// is showing; unnamed, it is the shown one.
    /// </summary>
    public Action<int, int, bool, bool, bool, string?, string?>? NavigationRequested { get; set; }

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
        SurfaceOutlineProcedure[]? symbols = null,
        bool fallback = false
    )
    {
        ArgumentNullException.ThrowIfNull(procedures);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new OutlineResultMessage("outlineResult", requestId, procedures, failed, symbols, fallback),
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

    /// <summary>Reports the outcome of an inline Locals value edit request back to the page (#549).</summary>
    public void ShowSetLocalValueResult(int requestId, bool ok, string? error = null)
    {
        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SetLocalValueResultMessage("setLocalValueResult", requestId, ok, error),
                EditorMessageContext.Default.SetLocalValueResultMessage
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

    /// <summary>Asks the page to format the active VBA module using Code Style rules before saving (#570).</summary>
    public bool RequestFormatBeforeSave(string moduleName, string? project)
    {
        if (!_loaded)
        {
            return false;
        }

        Post(
            JsonSerializer.Serialize(
                new FormatBeforeSaveMessage("formatBeforeSave", moduleName, project),
                EditorMessageContext.Default.FormatBeforeSaveMessage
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
        surface._overlay.FocusReclaimRetryDue = () => surface.FocusReclaimRetryDue?.Invoke();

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

    /// <summary>The page asked to replace across a scope: the search's shape plus the replacement, preserveCase flag, optional subset targets, and optional excluded targets.</summary>
    public Action<int, string, bool, bool, bool, bool, bool, string, string, SearchReplaceTarget[]?, SearchReplaceTarget[]?>? ReplaceAllRequested { get; set; }

    /// <summary>The page asked to replace one specific match in Project or All scope and refresh that module's hits (#644).</summary>
    public Action<int, string, bool, bool, bool, bool, bool, string, string, SearchReplaceTarget>? ReplaceMatchRequested { get; set; }

    /// <summary>
    /// Answers a search, echoing its id; replaced counts a replace's edits, and invalid
    /// says the query was a pattern that does not parse.
    /// </summary>
    public void ShowSearchResults(
        int id,
        SurfaceSearchMatch[] matches,
        bool truncated,
        int replaced = 0,
        bool invalid = false,
        string? singleModule = null,
        string? singleProject = null
    )
    {
        ArgumentNullException.ThrowIfNull(matches);

        if (!_loaded)
        {
            return;
        }

        Post(
            JsonSerializer.Serialize(
                new SearchResultMessage(
                    "searchResult",
                    id,
                    matches,
                    truncated,
                    replaced,
                    invalid,
                    singleModule,
                    singleProject
                ),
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

    /// <summary>Raised once, on the host thread, after a post-cooldown focus reclaim retry elapses.</summary>
    public Action? FocusReclaimRetryDue { get; set; }

    /// <summary>Arms a one-shot focus reclamation retry after cooldown.</summary>
    public void ArmFocusReclaimRetry(uint milliseconds) => _overlay?.StartFocusReclaimRetryTimer(milliseconds);

    /// <summary>Cancels any pending post-cooldown focus reclamation retry.</summary>
    public void CancelFocusReclaimRetry() => _overlay?.StopFocusReclaimRetryTimer();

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
    private string? _departedDocPendingStoredLines;

    public void Show(string moduleName, string? project, string text)
    {
        var previousActiveKey = _activeKey;
        var key = DocKey(moduleName, project);
        _activeKey = key;

        if (
            previousActiveKey is not null
                && !string.Equals(previousActiveKey, key, StringComparison.Ordinal)
                && _docs.TryGetValue(previousActiveKey, out var departedDoc)
        )
        {
            OfferStoredLines(departedDoc);
            _departedDocPendingStoredLines = departedDoc.StoredLines is { Length: > 0 } ? previousActiveKey : null;
        }

        if (!_docs.TryGetValue(key, out var doc))
        {
            doc = new OpenDoc
            {
                Module = moduleName,
                Project = project,
                Text = text,
                NativeBaseline = text
            };
            _docs[key] = doc;
            PostOpenDocument(doc);
            return;
        }

        if (doc.Unwritten || doc.DeferredInBreak)
        {
            if (doc.ClosedWhileDeferred)
            {
                doc.ClosedWhileDeferred = false;
                PostOpenDocument(doc);
            }

            return;
        }

        doc.NativeBaseline = text;
        doc.LastWritten = null;
        doc.StoredLines = null;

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

        if (_docs.TryGetValue(key, out var existing))
        {
            if (existing.ClosedWhileDeferred)
            {
                existing.ClosedWhileDeferred = false;
                PostOpenDocument(existing);
            }

            return;
        }

        var doc = new OpenDoc
        {
            Module = moduleName,
            Project = project,
            Text = text,
            NativeBaseline = text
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
}
