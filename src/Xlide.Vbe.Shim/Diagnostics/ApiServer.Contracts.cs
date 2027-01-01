using System.Text.Json.Serialization;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;

namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>What GET state answers.</summary>
public sealed record DebugStateReply(
    [property: JsonPropertyName("configuration")] string Configuration,
    [property: JsonPropertyName("shownModule")] string? ShownModule,
    [property: JsonPropertyName("shownProject")] string? ShownProject,
    [property: JsonPropertyName("debugMode")] string? DebugMode,
    [property: JsonPropertyName("hasUnwrittenEdits")] bool HasUnwrittenEdits,
    [property: JsonPropertyName("engineUp")] bool EngineUp,
    [property: JsonPropertyName("frame")] string Frame,
    /// <summary>
    /// What the frame's title bar ACTUALLY READS, off the window rather than out of our record of
    /// what we last wrote there. The distinction is the whole point: the host rewrites that window
    /// underneath us, and nothing here could see it happen until this was added.
    /// </summary>
    [property: JsonPropertyName("frameCaption")] string? FrameCaption,
    /// <summary>
    /// Whether the editor window is on screen, read off the window itself. The frame HANDLE was
    /// always here; whether the developer could see it was not, and closing the editor is the
    /// one gesture whose effect the door could not observe (frame?action=close posts the close
    /// and answers before the pump delivers it, so THIS is where its outcome is read).
    /// </summary>
    [property: JsonPropertyName("frameVisible")] bool FrameVisible,
    [property: JsonPropertyName("frameRect")] string FrameRect,
    [property: JsonPropertyName("documentArea")] string DocumentArea,
    [property: JsonPropertyName("documentAreaRect")] string DocumentAreaRect,
    [property: JsonPropertyName("paletteOpen")] bool PaletteOpen,
    [property: JsonPropertyName("paletteVisible")] bool PaletteVisible,
    [property: JsonPropertyName("surfaceReady")] bool SurfaceReady,
    [property: JsonPropertyName("devtoolsPort")] int DevToolsPort,
    /// <summary>The page's caret line, as the host last heard it; 0 before any selection arrived.</summary>
    [property: JsonPropertyName("caretLine")] int CaretLine = 0,
    /// <summary>
    /// The procedure that line is in, by the editor's own ProcOfLine on the shown module - the
    /// native answer the page's status-bar readout is held to. Null in the declarations section,
    /// and with nothing shown.
    /// </summary>
    [property: JsonPropertyName("procedureAtCaret")] string? ProcedureAtCaret = null,
    /// <summary>
    /// Whether the Object Browser palette's window carries an icon, read back off the window.
    /// The palette stamps the editor's own icon onto itself when it opens, so a palette reading
    /// false here is one the taskbar and Alt+Tab show as a blank window. False while none exists.
    /// </summary>
    [property: JsonPropertyName("paletteIcon")] bool PaletteIcon = false,
    /// <summary>Whether the developer temporarily switched out of XLIDE into the native VBE (#464).</summary>
    [property: JsonPropertyName("nativeVbeMode")] bool NativeVbeMode = false,
    /// <summary>Whether the floating native Immediate window toggle is currently open (#464).</summary>
    [property: JsonPropertyName("nativeImmediateOpen")] bool NativeImmediateOpen = false
);

/// <summary>
/// What a window action came to: whether the action itself TOOK, and what the window's
/// visibility reads now. For a posted close, `did` means posted and `visible` still reads true
/// at answer time - the pump has not delivered yet - so a caller polls `state.frameVisible`,
/// which is the same rule every posted effect on this door lives by.
/// </summary>
public sealed record DebugVisibilityReply(
    [property: JsonPropertyName("did")] bool Did,
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("visible")] bool Visible
);

/// <summary>One native editor window, as GET windows lists them. `hwnd` is the window's own
/// handle, for matching an object-model row to what enumeration or a screenshot found.</summary>
public sealed record DebugWindowRow(
    [property: JsonPropertyName("type")] int Type,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("visible")] bool Visible,
    [property: JsonPropertyName("hwnd")] int Hwnd = 0
);

public sealed record DebugWindowsReply([property: JsonPropertyName("windows")] DebugWindowRow[] Windows);

/// <summary>The captions of every RUNNING form, as GET userform lists them.</summary>
public sealed record DebugUserFormsReply([property: JsonPropertyName("forms")] string[] Forms);

/// <summary>
/// One live session on this machine, as GET sessions lists them: the fleet the inside door's
/// `@` prefix addresses. Deliberately WITHOUT ports, tokens, or agent urls: one door's caller
/// must not be handed the keys to every other door - a caller with file access reads the
/// discovery files itself, and the `@` proxy uses the keys without ever showing them.
/// </summary>
public sealed record DebugSessionRow(
    [property: JsonPropertyName("pid")] int Pid,
    [property: JsonPropertyName("host")] string Host,
    [property: JsonPropertyName("startedAt")] string StartedAt,
    [property: JsonPropertyName("self")] bool Self
);

public sealed record DebugSessionsReply([property: JsonPropertyName("sessions")] DebugSessionRow[] Sessions);

/// <summary>
/// The tests route's whole answer: what an action said, the support module's state, whether a
/// run is in flight, and every discovered test with its latest outcome - the same rows the
/// Tests pane paints, because the two are one snapshot.
/// </summary>
public sealed record DebugTestsReply(
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("support")] string Support,
    [property: JsonPropertyName("running")] bool Running,
    [property: JsonPropertyName("currentTest")] string? CurrentTest,
    [property: JsonPropertyName("ranAt")] string? RanAt,
    [property: JsonPropertyName("files")] Xlide.Vbe.Shim.Editor.TestFileMessage[] Files,
    [property: JsonPropertyName("rows")] Xlide.Vbe.Shim.Editor.TestRowMessage[] Rows
);

/// <summary>
/// One control of one editor menu, as GET menus lists them. `suppressed` is whether the surface
/// leaves it out - the difference between the editor's menu and the product's.
/// </summary>
public sealed record DebugMenuRow(
    [property: JsonPropertyName("index")] int Index,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("popup")] bool Popup,
    [property: JsonPropertyName("enabled")] bool Enabled,
    [property: JsonPropertyName("suppressed")] bool Suppressed
);

/// <summary>One analyzer rule as GET analysis lists it, with its legal severity moves.</summary>
public sealed record DebugAnalysisRuleRow(
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("title")] string Title,
    [property: JsonPropertyName("category")] string Category,
    [property: JsonPropertyName("defaultSeverity")] string DefaultSeverity,
    [property: JsonPropertyName("allowed")] string[] Allowed,
    [property: JsonPropertyName("suppressionScopes")] string[] SuppressionScopes,
    [property: JsonPropertyName("override")] string? Override
);

/// <summary>
/// The analyzer's rule catalog with the machine's standing overrides folded in, and - when the
/// request changed something - what happened, in words. `detail` is null on a bare read.
/// </summary>
public sealed record DebugAnalysisReply(
    [property: JsonPropertyName("detail")] string? Detail,
    [property: JsonPropertyName("settingsPath")] string SettingsPath,
    [property: JsonPropertyName("rules")] DebugAnalysisRuleRow[] Rules
);

public sealed record DebugMenusReply(
    [property: JsonPropertyName("path")] string Path,
    [property: JsonPropertyName("items")] DebugMenuRow[] Items
);

/// <summary>
/// One control carrying a command, as GET bars lists them: the bar it sits on, whether that bar
/// is on screen, and what this copy says about itself.
/// </summary>
public sealed record DebugBarRow(
    [property: JsonPropertyName("bar")] string Bar,
    [property: JsonPropertyName("barVisible")] bool BarVisible,
    [property: JsonPropertyName("enabled")] bool Enabled,
    [property: JsonPropertyName("state")] int State
);

/// <summary>
/// Every copy of one editor command, with the live project mode beside it.
///
/// `publishedMode` is what the page was last told and `mode` is what the active project says
/// RIGHT NOW - they are separate fields because the poll that publishes swallows its failures,
/// so the two can drift apart and a session can go on reporting break with nothing stopped.
/// `modeError` is why the live read failed, when it did.
/// </summary>
public sealed record DebugBarsReply(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("places")] DebugBarRow[] Places,
    [property: JsonPropertyName("enabledCount")] int EnabledCount,
    [property: JsonPropertyName("activeProject")] string? ActiveProject,
    [property: JsonPropertyName("mode")] int Mode,
    [property: JsonPropertyName("publishedMode")] string? PublishedMode,
    [property: JsonPropertyName("modeError")] string? ModeError
);

/// <summary>
/// What POST command, placement, breakpoint, and immediate answer.
///
/// `ran` means the editor ran it, not that the door was asked to. It used to mean the second thing:
/// the session method that executes a command computed the answer and returned void, so every one
/// of these replies said true and a script pressing Step Over outside break mode was told it had
/// stepped. `detail` carries the reason a false came back, because "this host has no such command"
/// and "the item was greyed" want different responses from a caller.
/// </summary>
public sealed record DebugCommandReply(
    [property: JsonPropertyName("ran")] bool Ran,
    [property: JsonPropertyName("command")] int Command,
    [property: JsonPropertyName("detail")] string Detail = ""
);

/// <summary>
/// A workbook closed through the door: which one, and what happened to its changes. The one
/// close no other route can perform safely - the immediate window's line runs inside the very
/// project a close would tear down (#13).
/// </summary>
public sealed record DebugFileReply(
    [property: JsonPropertyName("closed")] bool Closed,
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("savedChanges")] bool SavedChanges
);

/// <summary>A slice of the shim log, from a byte offset the caller advances.</summary>
public sealed record DebugLogReply(
    [property: JsonPropertyName("lines")] string[] Lines,
    [property: JsonPropertyName("next")] long Next
);

/// <summary>One message over a surface's wire, as GET messages lists them.</summary>
public sealed record DebugMessageRow(
    [property: JsonPropertyName("seq")] long Seq,
    [property: JsonPropertyName("at")] string At,
    [property: JsonPropertyName("surface")] string Surface,
    [property: JsonPropertyName("direction")] string Direction,
    [property: JsonPropertyName("text")] string Text
);

public sealed record DebugMessagesReply([property: JsonPropertyName("messages")] DebugMessageRow[] Messages);

public sealed record DebugErrorReply([property: JsonPropertyName("error")] string Error);

/// <summary>
/// A timeout that knows why. The editor's commonest reason for one is a modal dialog owning
/// the host thread, and window enumeration can see that without the thread the dialog is
/// holding - so a blocked answer names the dialog, its buttons, how long the host thread has
/// been silent, and whether the door answered a dialog it had raised itself.
/// </summary>
public sealed record DebugBlockedReply(
    [property: JsonPropertyName("error")] string Error,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    [property: JsonPropertyName("blockedBy")] string? BlockedBy,
    [property: JsonPropertyName("buttons")] string[] Buttons,
    [property: JsonPropertyName("dismissed")] string? Dismissed
);

/// <summary>
/// One native dialog standing in the process.
///
/// Text, not just Caption: every VBA compile error wears the caption "Microsoft Visual Basic for
/// Applications", so the caption alone cannot tell one from another and a harness reading only
/// captions learns that something is wrong but never what.
/// </summary>
public sealed record DebugDialogRow(
    [property: JsonPropertyName("window")] string Window,
    [property: JsonPropertyName("caption")] string Caption,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("buttons")] string[] Buttons,
    [property: JsonPropertyName("enabled")] bool Enabled
);

public sealed record DebugDialogsReply(
    [property: JsonPropertyName("dialogs")] DebugDialogRow[] Dialogs,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    /// <summary>
    /// WHAT THE WATCHER TOOK OFF THE SCREEN BEFORE THIS WAS ASKED, newest last.
    ///
    /// This route observes a thing that another part of this door is actively removing, and an
    /// instrument that changes what it measures has to say so in its own answer. An empty
    /// `dialogs` means one of two opposite things - nothing opened, or something opened and was
    /// cancelled a second ago - and reading it as the first when it was the second is a mistake
    /// that has been made here (2026-08-09: a menu item was driven, its dialog was cancelled by
    /// the guard, `dialogs` answered empty, and it read exactly like an item that never ran).
    ///
    /// The `guard` route has always reported this. Nobody checking whether a dialog appeared
    /// thinks to ask a route about the guard, so it is answered here as well.
    /// </summary>
    [property: JsonPropertyName("recentlyCleared")] string[] RecentlyCleared
);

/// <summary>
/// The dialog guard: whether it is on, and what it has taken off the screen.
///
/// Cleared is the important half. A guard that silently swallows a compile error turns a hang
/// into a mystery, which is a worse trade than the hang.
/// </summary>
public sealed record DebugGuardReply(
    [property: JsonPropertyName("on")] bool On,
    [property: JsonPropertyName("cleared")] string[] Cleared,
    [property: JsonPropertyName("standing")] int Standing
);

/// <summary>
/// What a compile said, as data rather than as a modal nobody can read from a script. Errors
/// is empty when the project compiles, which is the only summary worth trusting.
/// </summary>
public sealed record DebugCompileReply(
    [property: JsonPropertyName("compiled")] bool Compiled,
    [property: JsonPropertyName("errors")] string[] Errors,
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("started")] bool Started = true,
    [property: JsonPropertyName("detail")] string Detail = ""
);

/// <summary>
/// What an undo rename restored. `stopped` is the half that matters: an undo can put four modules
/// back and refuse the fifth, which leaves the project in neither state and is worth more than the
/// bare true this used to answer.
/// </summary>
public sealed record DebugUndoRenameReply(
    [property: JsonPropertyName("undone")] bool Undone,
    [property: JsonPropertyName("from")] string? From,
    [property: JsonPropertyName("to")] string? To,
    [property: JsonPropertyName("modules")] string[] Modules,
    [property: JsonPropertyName("stopped")] string? Stopped
);

/// <summary>
/// What became of a close the door asked for. Three answers rather than two: the tab went, the tab
/// stayed and here is why, or the developer is being asked and nothing has happened yet. That last
/// one is the reason this is not a bare boolean - a confirm standing on screen is neither a success
/// nor a failure, and a caller that knows which it got can answer the question instead of polling
/// to find out what happened.
/// </summary>
public sealed record DebugCloseReply(
    [property: JsonPropertyName("closed")] bool Closed,
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("awaiting")] string? Awaiting
);

/// <summary>
/// What became of a component the door was asked to add, rename or remove.
///
/// Name is read BACK from the component rather than echoed: the editor normalises names it
/// dislikes, and a fixture built on the name that was asked for rather than the one that exists
/// is a fixture that addresses something else.
/// </summary>
public sealed record DebugComponentReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("action")] string Action,
    [property: JsonPropertyName("files"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string[]? Files = null
);

/// <summary>One component of a VBA project, as the object model has it.</summary>
public sealed record DebugComponentRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("type")] int Type,
    [property: JsonPropertyName("lines")] int Lines,
    [property: JsonPropertyName("hasPane")] bool HasPane,
    /// <summary>
    /// For a CLASS module, whether it carries `Attribute VB_PredeclaredId = True` and so has a
    /// default instance - which decides whether its own bare name is a value or a type, and
    /// therefore whether the analyzer reports `Ticket.ChangeTest`.
    ///
    /// Null for every other kind, and for a class the saved document cannot answer for: the
    /// attribute is invisible in a code pane, so it is read from the package on disk, and a class
    /// added since the last save is not in it. Null here is what the analyzer is sent, and what
    /// keeps it silent - so this field is how a caller sees WHY a finding did or did not appear.
    /// </summary>
    [property: JsonPropertyName("predeclaredId")] bool? PredeclaredId = null,
    /// <summary>
    /// The folder the module's <c>'@Folder("Parent.Child")</c> annotation names, normalized, or
    /// null for a module carrying none. The same answer the explorer's folder view draws.
    /// </summary>
    [property: JsonPropertyName("folder")] string? Folder = null,
    /// <summary>
    /// For a DOCUMENT module, what its object is as the analyzer is told: `worksheet`, `chart`
    /// or `workbook` in Excel, `document` in Word. Null for every other kind and for a document
    /// that could not be classified, which the analyzer then holds only to what a worksheet and
    /// a chart share - so this is WHY `Public Sub Calculate()` in a sheet is or is not reported.
    /// </summary>
    [property: JsonPropertyName("documentType")] string? DocumentType = null
);

/// <summary>
/// What a workbook's VBA project actually contains, read from the object model.
///
/// The one question a harness could not ask without "Trust access to the VBA project object
/// model": not what the surface is SHOWING, but what is THERE. Building a fixture and then
/// checking it is the same question twice, and both were reaching outside for it.
/// </summary>
public sealed record DebugProjectReply(
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("projectId")] string? ProjectId,
    [property: JsonPropertyName("mode")] int Mode,
    [property: JsonPropertyName("components")] DebugComponentRow[] Components,
    /// <summary>
    /// The type libraries the project references, in the order it holds them.
    ///
    /// Here for the same reason <c>predeclaredId</c> is: it is WHY a finding did or did not
    /// appear. A project that references Word may write `Dim wd As Word.Application`, and one
    /// that does not gets `missing-library-reference` on the same line - a difference that lives
    /// nowhere in the text, so without this a caller looking at the finding has nothing to look
    /// at. Read from the same walk the engine's seed is built from, so the two cannot disagree.
    /// </summary>
    [property: JsonPropertyName("references")] DebugReferenceRow[]? References = null,
    /// <summary>
    /// Whether every reference was read. Only then are their NAMES sent, and only then does the
    /// analyzer report a type qualified by a library the project does not reference
    /// (`Dim c As ADODB.Connection` without ADO); false keeps that silent.
    /// </summary>
    [property: JsonPropertyName("referencesComplete")] bool ReferencesComplete = false
);

/// <summary>
/// What adding a library reference came to: which library, and whether it went on.
///
/// `added: false` with `ok: true` is the project having had it already, which is an answer
/// rather than a failure - the same shape the quick fix reports it with.
/// </summary>
public sealed record DebugReferenceAddedReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("library")] string Library,
    [property: JsonPropertyName("guid")] string LibraryId,
    [property: JsonPropertyName("added")] bool Added
);

/// <summary>One type library a project references, as the reference declares itself.</summary>
public sealed record DebugReferenceRow(
    [property: JsonPropertyName("name")] string Name,
    /// <summary>
    /// Its identity, empty for a broken one, which cannot be asked. Named `guid` on the wire
    /// because that is what the VBE calls the property this is read from.
    /// </summary>
    [property: JsonPropertyName("guid")] string LibraryId,
    /// <summary>
    /// Whether the VBE cannot resolve it. A broken reference is not sent to the engine, because
    /// the compiler cannot use it either - and a project whose Word reference is broken looks
    /// exactly like one that never had it if only the findings are read.
    /// </summary>
    [property: JsonPropertyName("broken")] bool Broken,
    /// <summary>
    /// Whether it is another VBA project rather than a type library (#207): an .xlam, a Word
    /// template. Such a reference has no GUID, so without this it reads as a library that lost one.
    /// </summary>
    [property: JsonPropertyName("project")] bool IsProject = false,
    /// <summary>The referenced file, for a project reference; null for a type library.</summary>
    [property: JsonPropertyName("path")] string? Path = null
);

/// <summary>
/// What an Immediate window line came to.
///
/// The route used to answer that an evaluation had been ASKED FOR: it posted the line to the host
/// thread and returned without waiting, so what the expression evaluated to, and whether it
/// failed, went only to the page. That is why the Immediate window had a route and no suite.
///
/// With no `text` the route reads instead, and `text` carries the whole window as it stands.
/// </summary>
public sealed record DebugImmediateReply(
    /// <summary>False when the evaluation did not finish inside the wait. The line still went in.</summary>
    [property: JsonPropertyName("ran")] bool Ran,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("failed")] bool Failed
);

/// <summary>
/// One open workbook, named the way the tree and the tab strip name it.
///
/// The plural of `project`, which answers about one. With two workbooks open there was no way to
/// discover the other's name from the host at all: a probe either knew it in advance or read the
/// page's tree, which is the surface's view rather than the object model's. Two workbooks holding
/// a module of the same name is a designed case here, and three separate defects have lived in
/// it, so a suite that cannot name the workbook it means cannot test any of them.
/// </summary>
public sealed record DebugProjectRow(
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("projectId")] string ProjectId,
    /// <summary>Components, with this product's own scratch module left out of the count.</summary>
    [property: JsonPropertyName("components")] int Components,
    /// <summary>Whether the surface is showing a module of this workbook.</summary>
    [property: JsonPropertyName("shown")] bool Shown
);

public sealed record DebugProjectsReply([property: JsonPropertyName("projects")] DebugProjectRow[] Projects);

/// <summary>
/// The ENGINE's copy of a module against the surface's.
///
/// Every finding is computed against the engine's copy, and it is maintained incrementally by
/// didChange rather than re-sent whole. When a squiggle is drawn in the wrong place, this is the
/// question that settles which side drifted, and it could not be asked before 2026-08-08.
/// </summary>
public sealed record DebugEngineSourceReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("engineHolds")] bool EngineHolds,
    [property: JsonPropertyName("engineLines")] int EngineLines,
    [property: JsonPropertyName("surfaceLines")] int SurfaceLines,
    [property: JsonPropertyName("engineContent")] string? EngineContent,
    [property: JsonPropertyName("surfaceContent")] string? SurfaceContent,
    [property: JsonPropertyName("engineText")] string? EngineText,
    [property: JsonPropertyName("surfaceText")] string? SurfaceText,
    /// <summary>True while a second engine process answers hover and completions (#219).</summary>
    [property: JsonPropertyName("quickLane")] bool QuickLane = false,
    /// <summary>Whether that process holds a live copy, and the copy reduced as the others are.
    /// It is told what the first is told, so these match engineHolds and engineContent.</summary>
    [property: JsonPropertyName("quickHolds")] bool QuickHolds = false,
    [property: JsonPropertyName("quickContent")] string? QuickContent = null
);

/// <summary>One pane the host's own editor holds open.</summary>
public sealed record DebugNativePaneRow(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    /// <summary>The workbook's text for this module, reduced to a comparable form.</summary>
    [property: JsonPropertyName("hostContent")] string? HostContent,
    /// <summary>
    /// The surface's copy of the same module, reduced the same way. Null when the surface holds
    /// no text for it, which is a different answer from holding the wrong text.
    /// </summary>
    [property: JsonPropertyName("surfaceContent")] string? SurfaceContent
);

/// <summary>
/// The HOST's editor, underneath the surface that covers it.
///
/// Run, Step, Compile and ToggleBreakpoint all act on the native active code pane and the caret
/// inside it, not on the page. When the two disagree, a Run executes somewhere the developer is
/// not looking and a breakpoint lands on the wrong line, with nothing on screen to say so. The
/// surface's own idea is carried alongside so the comparison is one reply rather than two.
/// </summary>
public sealed record DebugNativeReply(
    [property: JsonPropertyName("activeModule")] string? ActiveModule,
    [property: JsonPropertyName("activeProject")] string? ActiveProject,
    [property: JsonPropertyName("caretLine")] int CaretLine,
    [property: JsonPropertyName("caretColumn")] int CaretColumn,
    [property: JsonPropertyName("panes")] DebugNativePaneRow[] Panes,
    /// <summary>What the SURFACE believes it is showing, for the same-reply comparison.</summary>
    [property: JsonPropertyName("surfaceModule")] string? SurfaceModule,
    [property: JsonPropertyName("surfaceProject")] string? SurfaceProject,
    /// <summary>Lines in the native pane's code module. Names agreeing is not parity.</summary>
    [property: JsonPropertyName("nativeLines")] int NativeLines,
    /// <summary>Lines the surface holds for what it is showing.</summary>
    [property: JsonPropertyName("surfaceLines")] int SurfaceLines,
    /// <summary>
    /// The native pane's text reduced to a comparable form: length and hash, with line endings
    /// normalised and trailing blanks dropped. Null when there is no pane.
    /// </summary>
    [property: JsonPropertyName("nativeContent")] string? NativeContent,
    /// <summary>The same reduction of what the surface holds, so the two compare exactly.</summary>
    [property: JsonPropertyName("surfaceContent")] string? SurfaceContent,
    /// <summary>The native text itself, only when asked with `text=1`.</summary>
    [property: JsonPropertyName("nativeText")] string? NativeText,
    /// <summary>The surface's text itself, only when asked with `text=1`.</summary>
    [property: JsonPropertyName("surfaceText")] string? SurfaceText
);

/// <summary>The breakpoints one module carries, in line order.</summary>
public sealed record DebugBreakpointRow(
    [property: JsonPropertyName("module")] string Module,
    /// <summary>The workbook it belongs to. Two open workbooks can each hold the same module.</summary>
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("lines")] int[] Lines
);

/// <summary>
/// Every breakpoint the session is holding, and the mode it is in.
///
/// There was a way to SET one from the moment this door landed and no way to ask what is set,
/// which makes every debugger assertion a matter of remembering what the test did.
/// </summary>
public sealed record DebugBreakpointsReply(
    [property: JsonPropertyName("breakpoints")] DebugBreakpointRow[] Breakpoints,
    [property: JsonPropertyName("mode")] string? Mode
);

/// <summary>The developer's settings as they stand, after any change this request asked for.</summary>
public sealed record DebugSettingsReply(
    [property: JsonPropertyName("blockLayout")] string BlockLayout,
    [property: JsonPropertyName("continueCommentOnNewline")] bool ContinueCommentOnNewline,
    [property: JsonPropertyName("mirrorCommentSpacing")] bool MirrorCommentSpacing,
    /// <summary>A module xlide creates starts with Option Explicit.</summary>
    [property: JsonPropertyName("insertOptionExplicit")] bool InsertOptionExplicit,
    [property: JsonPropertyName("treeFollowsEditor")] bool TreeFollowsEditor,
    [property: JsonPropertyName("formatIndentSize")] int FormatIndentSize,
    /// <summary>Which planner decides an import or export: "xlide" or "builtIn".</summary>
    [property: JsonPropertyName("syncEngine")] string SyncEngine,
    /// <summary>What the designer canvas snaps POINTER gestures to: grid, objects or off.</summary>
    [property: JsonPropertyName("designerSnap")] string DesignerSnap,
    /// <summary>The grid's spacing in points.</summary>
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
    /// <summary>Projects excluded from linting, Problems, and Tests (#344).</summary>
    [property: JsonPropertyName("ignoredProjects")] string[]? IgnoredProjects = null,
    /// <summary>Whether the Outline pane auto-expands the active member on cursor follow.</summary>
    [property: JsonPropertyName("outlineAutoExpand")] bool OutlineAutoExpand = true,
    /// <summary>Explicitly configured display/analyzer language code, or empty when unset.</summary>
    [property: JsonPropertyName("language")] string Language = "",
    /// <summary>Whether the startup language welcome popup has been dismissed.</summary>
    [property: JsonPropertyName("languageWelcomeDismissed")] bool LanguageWelcomeDismissed = false,
    /// <summary>Detected Office or Windows display language tag (BCP-47).</summary>
    [property: JsonPropertyName("detectedLanguage")] string DetectedLanguage = "en-US",
    /// <summary>Configured monospace font family for code editors, or empty for default (#462).</summary>
    [property: JsonPropertyName("editorFontFamily")] string EditorFontFamily = "",
    /// <summary>Installed Windows TrueType/OpenType monospace font families (#462).</summary>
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
