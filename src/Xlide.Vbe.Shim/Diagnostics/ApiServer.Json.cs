using System.Text.Json.Serialization;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;

namespace Xlide.Vbe.Shim.Diagnostics;

/// <summary>Where a marker landed in the log, so a caller can read back from exactly there.</summary>
public sealed record DebugMarkReply(
    [property: JsonPropertyName("marked")] string Marked,
    [property: JsonPropertyName("at")] long At
);

/// <summary>One procedure in a module, as the analyzer sees it.</summary>
public sealed record DebugProcedureRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("line")] int Line
);

/// <summary>One attribute annotation as read from a module's code.</summary>
public sealed record DebugAnnotationRow(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("argument")] string? Argument,
    /// <summary>The procedure or variable it binds to; null for a module annotation.</summary>
    [property: JsonPropertyName("target")] string? Target,
    [property: JsonPropertyName("targetLine")] int? TargetLine,
    /// <summary>The spelling this product writes for it.</summary>
    [property: JsonPropertyName("canonical")] string Canonical
);

/// <summary>An annotation that cannot mean what it says where it sits.</summary>
public sealed record DebugAnnotationProblemRow(
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("message")] string Message
);

/// <summary>One procedure's hidden attributes.</summary>
public sealed record DebugMemberAttributesRow(
    [property: JsonPropertyName("member")] string Member,
    [property: JsonPropertyName("description")] string? Description,
    [property: JsonPropertyName("userMemId")] int? UserMemId,
    [property: JsonPropertyName("hotkey")] string? Hotkey
);

/// <summary>One module-level variable's description attribute.</summary>
public sealed record DebugVariableDescriptionRow(
    [property: JsonPropertyName("variable")] string Variable,
    [property: JsonPropertyName("description")] string Description
);

/// <summary>The attributes the saved module carries, module-level and per member.</summary>
public sealed record DebugAttributeSetRow(
    [property: JsonPropertyName("description")] string? Description,
    [property: JsonPropertyName("predeclaredId")] bool? PredeclaredId,
    [property: JsonPropertyName("exposed")] bool? Exposed,
    [property: JsonPropertyName("members")] DebugMemberAttributesRow[] Members,
    [property: JsonPropertyName("variables")] DebugVariableDescriptionRow[] Variables
);

/// <summary>One disagreement between an annotation and an attribute, as the Problems pane files it.</summary>
public sealed record DebugDriftRow(
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("message")] string Message,
    [property: JsonPropertyName("annotation")] string? Annotation,
    [property: JsonPropertyName("target")] string? Target,
    [property: JsonPropertyName("occurrence")] int Occurrence
);

/// <summary>
/// A module's attribute annotations, the attributes its saved copy carries, and the drift between
/// them. `attributesKnown` false means the saved workbook cannot vouch for the module (never saved
/// since it was added) and `attributes` is null; `asserted` true means this session wrote the
/// attributes and the file has not been saved since, so `attributes` is what was written.
/// </summary>
public sealed record DebugAttributesReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("kind")] string Kind,
    /// <summary>Whether attributes can be written to this module at all: a standard or class module.</summary>
    [property: JsonPropertyName("writable")] bool Writable,
    [property: JsonPropertyName("attributesKnown")] bool AttributesKnown,
    [property: JsonPropertyName("asserted")] bool Asserted,
    [property: JsonPropertyName("annotations")] DebugAnnotationRow[] Annotations,
    [property: JsonPropertyName("problems")] DebugAnnotationProblemRow[] Problems,
    [property: JsonPropertyName("attributes")] DebugAttributeSetRow? Attributes,
    [property: JsonPropertyName("drift")] DebugDriftRow[] Drift
);

/// <summary>What an apply or a remove came to: each change in words, and what was skipped with its reason.</summary>
public sealed record DebugAttributesAppliedReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("changes")] string[] Changes,
    [property: JsonPropertyName("skipped")] string[] Skipped
);

/// <summary>A module's shape without reading its text and parsing it again in the caller.</summary>
public sealed record DebugOutlineReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("procedures")] DebugProcedureRow[] Procedures
);

/// <summary>One document the HOST is holding text for, and whether the page was given it.</summary>
public sealed record DebugDocumentRow(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("lines")] int Lines,
    [property: JsonPropertyName("unwritten")] bool Unwritten,
    [property: JsonPropertyName("active")] bool Active
);

/// <summary>
/// The documents the surface holds. Which modules have TEXT and which merely have tabs are
/// different lists, and two defects came from nothing ever showing the difference.
/// </summary>
public sealed record DebugDocumentsReply(
    [property: JsonPropertyName("documents")] DebugDocumentRow[] Documents,
    [property: JsonPropertyName("shownModule")] string? ShownModule
);

/// <summary>
/// The start-of-session questions, answered together: is this session running the code that
/// was just built, and is everything that should be attached attached. Findings is empty when
/// nothing is wrong, which is the only summary worth trusting.
/// </summary>
public sealed record DebugDoctorReply(
    [property: JsonPropertyName("healthy")] bool Healthy,
    [property: JsonPropertyName("shimPath")] string ShimPath,
    [property: JsonPropertyName("shimBuiltUtc")] string ShimBuiltUtc,
    [property: JsonPropertyName("bundleBuiltUtc")] string BundleBuiltUtc,
    [property: JsonPropertyName("pageBuildStamp")] string PageBuildStamp,
    [property: JsonPropertyName("engineUp")] bool EngineUp,
    [property: JsonPropertyName("ghostReadersUp")] bool GhostReadersUp,
    [property: JsonPropertyName("surfaceReady")] bool SurfaceReady,
    [property: JsonPropertyName("findings")] string[] Findings,
    /// <summary>
    /// The native editor's windows and toolbars this session hid and will show again when it
    /// stops (#191). Null before the session has hidden anything.
    /// </summary>
    [property: JsonPropertyName("nativeLayout")] Xlide.Vbe.Core.Editor.NativeLayout? NativeLayout = null
);

/// <summary>
/// Everything a bug report needs, captured at one moment. Evidence gathered request by
/// request describes several different moments, and the interesting one is usually the one
/// that has already passed.
/// </summary>
public sealed record DebugJournalReply(
    [property: JsonPropertyName("capturedAt")] string CapturedAt,
    [property: JsonPropertyName("pid")] int Pid,
    [property: JsonPropertyName("state")] string State,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    [property: JsonPropertyName("dialogs")] DebugDialogRow[] Dialogs,
    [property: JsonPropertyName("placementMs")] long[] PlacementMs,
    [property: JsonPropertyName("marshalMs")] long[] MarshalMs,
    [property: JsonPropertyName("messages")] DebugMessageRow[] Messages,
    [property: JsonPropertyName("log")] string[] Log
);

/// <summary>Whether a stated claim held, and what was there instead when it did not.</summary>
public sealed record DebugAssertReply(
    [property: JsonPropertyName("held")] bool Held,
    [property: JsonPropertyName("claim")] string Claim,
    [property: JsonPropertyName("expected")] string Expected,
    [property: JsonPropertyName("saw")] string Saw
);

/// <summary>The requests this door has served, as a script that can be replayed.</summary>
/// <summary>One route's share of the door's own time.</summary>
public sealed record DebugRouteCost(
    [property: JsonPropertyName("route")] string Route,
    [property: JsonPropertyName("count")] long Count,
    [property: JsonPropertyName("totalMs")] long TotalMs,
    [property: JsonPropertyName("maxMs")] long MaxMs
);

public sealed record DebugHistoryReply(
    [property: JsonPropertyName("requests")] string[] Requests,
    [property: JsonPropertyName("script")] string Script,
    /// <summary>Each route's count, total and worst time, slowest total first.</summary>
    [property: JsonPropertyName("routeCosts")] DebugRouteCost[] RouteCosts
);

/// <summary>Recent raw durations, for percentiles a running maximum cannot give.</summary>
public sealed record DebugPerfReply(
    [property: JsonPropertyName("placementMs")] long[] PlacementMs,
    [property: JsonPropertyName("marshalMs")] long[] MarshalMs,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    /// <summary>Per analyzer method, most time spent first. The largest cost in the product.</summary>
    [property: JsonPropertyName("engine")] EngineMethodCost[] Engine,
    /// <summary>Individual analyzer calls over the slow threshold, newest first: the tail.</summary>
    [property: JsonPropertyName("engineSlowest")] EngineSlowCall[] EngineSlowest,
    /// <summary>How long the engine figures cover, since they can be reset per experiment.</summary>
    [property: JsonPropertyName("engineWindowMs")] long EngineWindowMs,
    /// <summary>
    /// The host-thread reads of module source over COM, timed: the tab-switch and analysis-pass
    /// cost of C7/C8. `hostReadMs` is the recent durations; `charsLast`/`fullTransfersLast` are
    /// the size and component count of the last read; `skippedTotal` counts components a
    /// pre-check let through without transferring their text (0 until that skip exists).
    /// </summary>
    [property: JsonPropertyName("hostReadMs")] long[] HostReadMs,
    [property: JsonPropertyName("hostReadCharsLast")] long HostReadCharsLast,
    [property: JsonPropertyName("hostReadFullTransfersLast")] long HostReadFullTransfersLast,
    [property: JsonPropertyName("hostReadSkippedTotal")] long HostReadSkippedTotal,
    /// <summary>
    /// PublishModules passes, timed in MICROSECONDS because the unchanged pass sits under a
    /// millisecond: the per-tick cost of the pane walk and the per-workbook Saved reads that
    /// run before the change-key can say nothing changed (the audit's B23).
    /// </summary>
    [property: JsonPropertyName("publishUs")] long[] PublishUs,
    [property: JsonPropertyName("publishCount")] long PublishCount,
    /// One page edit handled on the host thread, in MICROSECONDS: the shadow rebuilt and the
    /// engine told. The first edit to a module carries its whole text to the engine (#105).
    [property: JsonPropertyName("editUs")] long[] EditUs,
    [property: JsonPropertyName("editCount")] long EditCount
);

/// <summary>
/// What a script run in the page answered with.
///
/// Two fields for one answer, because the encoding bit twice. `result` is the browser's own JSON
/// of the value, so a script returning a STRING comes back quoted - and a script returning a
/// JSON string comes back quoted twice. One parse then leaves a string that reads as an object
/// right up until every property of it is undefined, which is a probe reporting false for
/// something that worked (2026-08-07). `value` is that unwrapped as far as it goes, so a caller
/// that wants the answer can read the answer.
/// </summary>
public sealed record DebugEvalReply(
    [property: JsonPropertyName("answered")] bool Answered,
    [property: JsonPropertyName("errorCode")] int ErrorCode,
    [property: JsonPropertyName("result")] string Result,
    [property: JsonPropertyName("value")] System.Text.Json.Nodes.JsonNode? Value
);

/// <summary>
/// A condition waited for in the page: whether it came true, and how long it took. Elapsed
/// is the interesting half when it did - a condition met in 4ms and one met in 4 seconds are
/// different facts about the same PASS.
/// </summary>
public sealed record DebugAwaitReply(
    [property: JsonPropertyName("met")] bool Met,
    [property: JsonPropertyName("elapsedMs")] int ElapsedMs,
    [property: JsonPropertyName("detail")] string Detail
);

/// <summary>
/// One element the page holds: where it is, what it is, and - when asked - which CSS rules
/// claim a property and what the winner computed to. The rule list is the point: a page
/// sharing a stylesheet with a large bundle loses arguments it never knew it was having.
/// </summary>
public sealed record DebugElementRow(
    [property: JsonPropertyName("tag")] string Tag,
    [property: JsonPropertyName("id")] string Id,
    [property: JsonPropertyName("classes")] string Classes,
    [property: JsonPropertyName("hidden")] bool Hidden,
    [property: JsonPropertyName("x")] int X,
    [property: JsonPropertyName("y")] int Y,
    [property: JsonPropertyName("w")] int W,
    [property: JsonPropertyName("h")] int H,
    [property: JsonPropertyName("styles")] Dictionary<string, string> Styles,
    [property: JsonPropertyName("rules")] string[] Rules
);

/// <summary>One timed run of a named scenario, in milliseconds.</summary>
public sealed record DebugBenchReply(
    [property: JsonPropertyName("what")] string What,
    [property: JsonPropertyName("runs")] int Runs,
    [property: JsonPropertyName("minMs")] double MinMs,
    [property: JsonPropertyName("medianMs")] double MedianMs,
    [property: JsonPropertyName("p95Ms")] double P95Ms,
    [property: JsonPropertyName("maxMs")] double MaxMs,
    [property: JsonPropertyName("samplesMs")] double[] SamplesMs,
    [property: JsonPropertyName("detail")] string Detail
);

/// <summary>A page reload, and what came back: how long to ready, and which bundle it is.</summary>
public sealed record DebugReloadReply(
    [property: JsonPropertyName("ready")] bool Ready,
    [property: JsonPropertyName("elapsedMs")] int ElapsedMs,
    [property: JsonPropertyName("pageBuildStamp")] string PageBuildStamp,
    [property: JsonPropertyName("bundleBuiltUtc")] string BundleBuiltUtc,
    [property: JsonPropertyName("stale")] bool Stale
);

/// <summary>One property of an untouched control: what it is called, and what it holds.</summary>
public sealed record DebugDefaultRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("value")] string Value
);

/// <summary>A kind's whole inventory, measured from a bare instance of its coclass.</summary>
public sealed record DebugDefaultsReply(
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("count")] int Count,
    [property: JsonPropertyName("properties")] DebugDefaultRow[] Properties
);

/// <summary>The Locals ghost's feed as data, for the debug-side suite.</summary>
public sealed record DebugLocalsReply(
    [property: JsonPropertyName("context")] string? Context,
    [property: JsonPropertyName("rows")] Editor.SurfaceLocalRow[] Rows
);

/// <summary>The Watch ghost's feed as data.</summary>
public sealed record DebugWatchesReply(
    [property: JsonPropertyName("stopped")] bool Stopped,
    [property: JsonPropertyName("rows")] Editor.SurfaceWatchRow[] Rows,
    [property: JsonPropertyName("context")] string? Context = null
);

/// <summary>One analyzer finding, as GET problems lists them.</summary>
public sealed record DebugFindingRow(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("message")] string Message,
    /// <summary>
    /// `unnecessary` where the range is code the module does not need, null otherwise. The
    /// surface fades such a range rather than underlining it, so a caller that draws findings
    /// can draw them the way the editor does - which is the api mirroring the UI rather than
    /// describing a different product.
    /// </summary>
    [property: JsonPropertyName("tag")] string? Tag = null,
    [property: JsonPropertyName("project")] string? Project = null,
    [property: JsonPropertyName("projectId")] string? ProjectId = null
);

public sealed record DebugProblemsReply([property: JsonPropertyName("findings")] DebugFindingRow[] Findings);

/// <summary>
/// What a forced finalizer drain saw. `survived: true` in the reply is the whole answer: if a
/// leaked wrapper had been waiting, this call would not have returned at all.
/// </summary>
public sealed record DebugDrainReply(
    [property: JsonPropertyName("wrappersLiveBefore")] long WrappersLiveBefore,
    [property: JsonPropertyName("wrappersLiveAfter")] long WrappersLiveAfter,
    [property: JsonPropertyName("survived")] bool Survived
);

/// <summary>A module's text, read through the session's own reader.</summary>
public sealed record DebugModuleReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("text")] string Text,
    [property: JsonPropertyName("projectId")] string? ProjectId = null
);

/// <summary>Confirmation reply for POST module, preserving ran/command/detail alongside write metadata.</summary>
public sealed record DebugModuleWriteReply(
    [property: JsonPropertyName("ran")] bool Ran,
    [property: JsonPropertyName("command")] int Command,
    [property: JsonPropertyName("detail")] string Detail,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("projectId")] string? ProjectId,
    [property: JsonPropertyName("round")] int? Round,
    [property: JsonPropertyName("syncedBuffer")] bool SyncedBuffer
);

/// <summary>
/// A UserForm's design: the form's own look, then every control with its identity, geometry
/// and the first ring of appearance. A property a control does not carry is null rather than
/// guessed, which is the difference between an honest canvas and an approximation that lies.
/// </summary>
public sealed record DebugDesignerReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("form")] DebugDesignerForm Form,
    [property: JsonPropertyName("controls")] DebugDesignerControl[] Controls
);

public sealed record DebugDesignerForm(
    [property: JsonPropertyName("caption")] string? Caption,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height,
    [property: JsonPropertyName("insideWidth")] double? InsideWidth,
    [property: JsonPropertyName("insideHeight")] double? InsideHeight,
    [property: JsonPropertyName("backColor")] int? BackColor,
    [property: JsonPropertyName("foreColor")] int? ForeColor,
    [property: JsonPropertyName("zoom")] int? Zoom,
    [property: JsonPropertyName("picture")] DebugDesignerPicture? Picture
);

public sealed record DebugDesignerControl(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("parent")] string? Parent,
    [property: JsonPropertyName("left")] double? Left,
    [property: JsonPropertyName("top")] double? Top,
    [property: JsonPropertyName("width")] double? Width,
    [property: JsonPropertyName("height")] double? Height,
    [property: JsonPropertyName("tabIndex")] int? TabIndex,
    /// <summary>Whether Tab STOPS here, which is a different question from whether the control
    /// holds a place in the order. A Label is in the sequence with this false - Tab walks past it
    /// and its accelerator moves focus to the control after it - and an Image, which has no
    /// TabStop at all, answers null beside a null TabIndex.</summary>
    [property: JsonPropertyName("tabStop")] bool? TabStop,
    [property: JsonPropertyName("visible")] bool? Visible,
    [property: JsonPropertyName("enabled")] bool? Enabled,
    [property: JsonPropertyName("caption")] string? Caption,
    [property: JsonPropertyName("foreColor")] int? ForeColor,
    [property: JsonPropertyName("backColor")] int? BackColor,
    [property: JsonPropertyName("borderStyle")] int? BorderStyle,
    [property: JsonPropertyName("specialEffect")] int? SpecialEffect,
    [property: JsonPropertyName("groupName")] string? GroupName,
    [property: JsonPropertyName("font")] DebugDesignerFont? Font,
    /// <summary>What the control's Picture HOLDS, and how it is placed. The pixels are not
    /// here on purpose - a bitmap in base64 is megabytes and this route is read in loops - so
    /// it answers the kind, the size in pixels, and the placement properties.</summary>
    [property: JsonPropertyName("picture")] DebugDesignerPicture? Picture
);

/// <summary>
/// A picture as the api describes one: what it is, how big, and where it sits. Enough to assert
/// that a picture arrived, that it is the one that was written, and that it was placed - without
/// the bytes, which belong in a photograph of the running form rather than in a JSON reply.
/// </summary>
public sealed record DebugDesignerPicture(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("width")] int? Width,
    [property: JsonPropertyName("height")] int? Height,
    [property: JsonPropertyName("sizeMode")] int? SizeMode,
    [property: JsonPropertyName("alignment")] int? Alignment,
    [property: JsonPropertyName("tiling")] bool? Tiling,
    [property: JsonPropertyName("position")] int? Position
);

public sealed record DebugDesignerFont(
    [property: JsonPropertyName("name")] string? Name,
    [property: JsonPropertyName("size")] double? Size,
    [property: JsonPropertyName("bold")] bool? Bold,
    [property: JsonPropertyName("italic")] bool? Italic
);

/// <summary>What a designer edit came to, with the name the designer actually assigned.</summary>
public sealed record DebugDesignerEditReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("action")] string Action,
    [property: JsonPropertyName("name")] string? Name,
    [property: JsonPropertyName("type")] string? Type,
    [property: JsonPropertyName("detail")] string? Detail
);

/// <summary>
/// The SAVED baseline for one form: which properties the workbook's own storage records as not
/// the file format default, per control. `saved` false means there is nothing on disk to read -
/// a workbook never saved, or a form added since the last save - and the walk falls back to
/// comparing against a bare coclass.
///
/// It exists so the two implementations of the same read can be pointed at one workbook and
/// diffed: this one, and tools\harness\saved-design.mjs.
/// </summary>
public sealed record DebugDesignerBaselineReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    /// <summary>The host document's path on disk: a file, whatever host holds the project.</summary>
    [property: JsonPropertyName("file")] string? File,
    [property: JsonPropertyName("saved")] bool Saved,
    [property: JsonPropertyName("controls")] DebugDesignerBaselineRow[] Controls
);

/// <summary>One control's path under the form, and what its masks name.</summary>
public sealed record DebugDesignerBaselineRow(
    [property: JsonPropertyName("path")] string Path,
    [property: JsonPropertyName("changed")] string[] Changed
);

/// <summary>The form as markup: the same walk the JSON read makes, projected through Core's printer.</summary>
public sealed record DebugDesignerMarkupReply(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("project")] string? Project,
    [property: JsonPropertyName("markup")] string Markup
);

/// <summary>
/// What a markup apply came to. `ok` false means it stopped partway: what is listed landed
/// before the refusal, `detail` says where it stopped, and `notes` carries the rows the diff
/// deliberately would not touch (pages, unknown kinds without a ProgId).
/// </summary>
public sealed record DebugDesignerApplyReply(
    [property: JsonPropertyName("ok")] bool Ok,
    [property: JsonPropertyName("added")] string[] Added,
    [property: JsonPropertyName("removed")] string[] Removed,
    [property: JsonPropertyName("set")] int Set,
    [property: JsonPropertyName("detail")] string? Detail,
    [property: JsonPropertyName("notes")] string[] Notes
);

/// <summary>The counters behind the regression classes this product has lived through.</summary>
public sealed record DebugStatsReply(
    [property: JsonPropertyName("uptimeSeconds")] long UptimeSeconds,
    [property: JsonPropertyName("managedMemoryBytes")] long ManagedMemoryBytes,
    [property: JsonPropertyName("workingSetBytes")] long WorkingSetBytes,
    [property: JsonPropertyName("handleCount")] int HandleCount,
    [property: JsonPropertyName("gcCounts")] int[] GcCounts,
    [property: JsonPropertyName("placementFullPasses")] long PlacementFullPasses,
    [property: JsonPropertyName("placementFastPasses")] long PlacementFastPasses,
    [property: JsonPropertyName("placementFastTotalMs")] long PlacementFastTotalMs,
    [property: JsonPropertyName("placementFastMaxMs")] long PlacementFastMaxMs,
    [property: JsonPropertyName("windowEvents")] long WindowEvents,
    [property: JsonPropertyName("refreshPasses")] long RefreshPasses,
    [property: JsonPropertyName("refreshTotalMs")] long RefreshTotalMs,
    [property: JsonPropertyName("refreshMaxMs")] long RefreshMaxMs,
    [property: JsonPropertyName("overlayMs")] long OverlayMs,
    [property: JsonPropertyName("browserMs")] long BrowserMs,
    [property: JsonPropertyName("browserCalls")] long BrowserCalls,
    [property: JsonPropertyName("placementLastMs")] long PlacementLastMs,
    [property: JsonPropertyName("placementMaxMs")] long PlacementMaxMs,
    [property: JsonPropertyName("marshalCount")] long MarshalCount,
    [property: JsonPropertyName("marshalLastMs")] long MarshalLastMs,
    [property: JsonPropertyName("marshalMaxMs")] long MarshalMaxMs,
    [property: JsonPropertyName("logLines")] long LogLines,
    [property: JsonPropertyName("pollIntervalMs")] long PollIntervalMs,
    [property: JsonPropertyName("messagesToPage")] long MessagesToPage,
    [property: JsonPropertyName("messagesToHost")] long MessagesToHost,
    [property: JsonPropertyName("heartbeatAgeMs")] long HeartbeatAgeMs,
    [property: JsonPropertyName("dialogsStanding")] int DialogsStanding,
    /// <summary>
    /// Wrappers built over the editor's objects, given back, and still held.
    ///
    /// COUNTED BECAUSE THE ALTERNATIVE IS A CRASH REPORT. A wrapper holds its own reference on an
    /// apartment-threaded object; one that is never disposed is given back by the FINALIZER
    /// THREAD instead, where releasing it is an access violation the runtime cannot throw and so
    /// ends the host process. The damage also surfaces late and elsewhere: on 2026-08-07 one leak
    /// was reported once against this library, once against VBE7.DLL, and twice as heap
    /// corruption inside ntdll. `live` should return to its resting level after an operation; one
    /// that only climbs is that crash, seen early enough to fix.
    /// </summary>
    [property: JsonPropertyName("comWrappersTaken")] long ComWrappersTaken,
    [property: JsonPropertyName("comWrappersGivenBack")] long ComWrappersGivenBack,
    [property: JsonPropertyName("comWrappersDisposed")] long ComWrappersDisposed,
    [property: JsonPropertyName("comWrappersLive")] long ComWrappersLive,
    /// <summary>
    /// The marshal lane's own eyes. The lane is a single file of work items crossing to the
    /// host thread, and one item that will not finish starves every request behind it while
    /// the heartbeat ticks on - a door dark for four minutes read as "VBA is running your
    /// code" when the holder was a reload's teardown (#12, chaos seed 2009959200). `laneHolder`
    /// is the route whose work is ON the host thread right now, null when the lane is free;
    /// `laneHeldMs` is how long it has held. Served without the host thread, which is the
    /// point: this is readable precisely when the lane is not.
    /// </summary>
    [property: JsonPropertyName("laneHolder")] string? LaneHolder,
    [property: JsonPropertyName("laneHeldMs")] long LaneHeldMs,
    /// <summary>
    /// The marshal QUEUE, the layer under the lane holder. `marshalQueueDepth` is how many
    /// actions are waiting to reach the host thread; `marshalLastDrainMs` how long since the
    /// drain last ran; `marshalLastEnqueueMs` how long since one was queued. laneHolder says
    /// what is EXECUTING; this says what is WAITING and whether the drain is running at all -
    /// depth high with a stale drain age is the WndProc not dispatching the drain, which is
    /// the shape #12's freeze wore while the debug poll's own timer kept firing. -1 ages mean
    /// the counter has not fired yet.
    /// </summary>
    [property: JsonPropertyName("marshalQueueDepth")] int MarshalQueueDepth,
    [property: JsonPropertyName("marshalLastDrainMs")] long MarshalLastDrainMs,
    [property: JsonPropertyName("marshalLastEnqueueMs")] long MarshalLastEnqueueMs,
    /// <summary>
    /// The .NET thread pool, which is what actually runs this door: the listener hands every
    /// connection to `Task.Run`, and a request that is waiting on the host thread OCCUPIES its
    /// pool thread for the whole three-second budget. Enough of those at once and the pool has
    /// no thread left to start the next `Serve` - so a request arrives at the socket and is
    /// never processed at all, which looks from outside exactly like a door that has gone dark
    /// while the machinery it would have used sits idle. That is the shape #12's freeze wore
    /// (marshal queue empty, requests not arriving), and these three are how it is told apart
    /// from a genuinely stuck host thread. `poolBusyWorkers` is threads in use, `poolPending`
    /// work items queued and not yet started, `poolThreads` the pool's current size.
    /// </summary>
    [property: JsonPropertyName("poolBusyWorkers")] int PoolBusyWorkers,
    [property: JsonPropertyName("poolPending")] long PoolPending,
    [property: JsonPropertyName("poolThreads")] int PoolThreads
);

/// <summary>The `agent` front door: identity, orientation, and the trail onward.</summary>
public sealed record DebugAgentReply(
    [property: JsonPropertyName("product")] string Product,
    [property: JsonPropertyName("what")] string What,
    [property: JsonPropertyName("host")] string Host,
    [property: JsonPropertyName("pid")] int Pid,
    [property: JsonPropertyName("shimBuiltUtc")] string ShimBuiltUtc,
    [property: JsonPropertyName("engineUp")] bool EngineUp,
    [property: JsonPropertyName("baseUrl")] string BaseUrl,
    [property: JsonPropertyName("howToCall")] string HowToCall,
    [property: JsonPropertyName("insideDoor")] string InsideDoor,
    [property: JsonPropertyName("startHere")] string[] StartHere,
    [property: JsonPropertyName("next")] Dictionary<string, string> Next
);

/// <summary>One route as `agent/routes` and `agent/route` teach it.</summary>
public sealed record DebugAgentRouteRow(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("method")] string Method,
    [property: JsonPropertyName("args")] string Args,
    [property: JsonPropertyName("what")] string What,
    [property: JsonPropertyName("example")] string Example,
    [property: JsonPropertyName("bareGetIsSafe")] bool BareGetIsSafe,
    [property: JsonPropertyName("insideDoor")] string InsideDoor,
    [property: JsonPropertyName("note")] string? Note
);

public sealed record DebugAgentRoutesReply(
    [property: JsonPropertyName("count")] int Count,
    [property: JsonPropertyName("methodNote")] string MethodNote,
    [property: JsonPropertyName("insideDoorNote")] string InsideDoorNote,
    [property: JsonPropertyName("routes")] DebugAgentRouteRow[] Routes,
    [property: JsonPropertyName("next")] Dictionary<string, string> Next
);

/// <summary>One recipe: a goal and the ordered request lines that reach it.</summary>
public sealed record DebugAgentExample(
    [property: JsonPropertyName("goal")] string Goal,
    [property: JsonPropertyName("steps")] string[] Steps,
    [property: JsonPropertyName("note")] string? Note
);

public sealed record DebugAgentExamplesReply(
    [property: JsonPropertyName("examples")] DebugAgentExample[] Examples,
    [property: JsonPropertyName("next")] Dictionary<string, string> Next
);

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase)]
[JsonSerializable(typeof(DebugStateReply))]
[JsonSerializable(typeof(DebugVisibilityReply))]
[JsonSerializable(typeof(DebugWindowRow))]
[JsonSerializable(typeof(DebugWindowsReply))]
[JsonSerializable(typeof(DebugUserFormsReply))]
[JsonSerializable(typeof(DebugSessionsReply))]
[JsonSerializable(typeof(DebugTestsReply))]
[JsonSerializable(typeof(DebugMenusReply))]
[JsonSerializable(typeof(DebugAnalysisRuleRow))]
[JsonSerializable(typeof(DebugAnalysisReply))]
[JsonSerializable(typeof(DebugBarsReply))]
[JsonSerializable(typeof(DebugCommandReply))]
[JsonSerializable(typeof(DebugFileReply))]
[JsonSerializable(typeof(DebugCloseReply))]
[JsonSerializable(typeof(DebugUndoRenameReply))]
[JsonSerializable(typeof(DebugLogReply))]
[JsonSerializable(typeof(DebugMessageRow))]
[JsonSerializable(typeof(DebugMessagesReply))]
[JsonSerializable(typeof(DebugDefaultsReply))]
[JsonSerializable(typeof(DebugLocalsReply))]
[JsonSerializable(typeof(DebugWatchesReply))]
[JsonSerializable(typeof(DebugFindingRow))]
[JsonSerializable(typeof(DebugProblemsReply))]
[JsonSerializable(typeof(DebugDrainReply))]
[JsonSerializable(typeof(DebugModuleReply))]
[JsonSerializable(typeof(DebugModuleWriteReply))]
[JsonSerializable(typeof(DebugDesignerReply))]
[JsonSerializable(typeof(DebugDesignerForm))]
[JsonSerializable(typeof(DebugDesignerControl))]
[JsonSerializable(typeof(DebugDesignerControl[]))]
[JsonSerializable(typeof(DebugDesignerFont))]
[JsonSerializable(typeof(DebugDesignerEditReply))]
[JsonSerializable(typeof(DebugDesignerBaselineReply))]
[JsonSerializable(typeof(DebugDesignerBaselineRow))]
[JsonSerializable(typeof(DebugDesignerBaselineRow[]))]
[JsonSerializable(typeof(DebugDesignerMarkupReply))]
[JsonSerializable(typeof(DebugDesignerApplyReply))]
[JsonSerializable(typeof(DebugStatsReply))]
[JsonSerializable(typeof(DebugErrorReply))]
[JsonSerializable(typeof(DebugBlockedReply))]
[JsonSerializable(typeof(DebugDialogRow))]
[JsonSerializable(typeof(DebugDialogsReply))]
[JsonSerializable(typeof(DebugGuardReply))]
[JsonSerializable(typeof(DebugComponentReply))]
[JsonSerializable(typeof(DebugImmediateReply))]
[JsonSerializable(typeof(DebugProjectsReply))]
[JsonSerializable(typeof(DebugProjectRow))]
[JsonSerializable(typeof(DebugProjectReply))]
[JsonSerializable(typeof(DebugReferenceAddedReply))]
[JsonSerializable(typeof(DebugSettingsReply))]
[JsonSerializable(typeof(CodeStyleSettings))]
[JsonSerializable(typeof(CodeStyleRuleOverride))]
[JsonSerializable(typeof(CodeStyleAutoStyleSettings))]
[JsonSerializable(typeof(Xlide.Vbe.Shim.Updates.UpdateStateReply))]
[JsonSerializable(typeof(DebugEngineSourceReply))]
[JsonSerializable(typeof(DebugNativeReply))]
[JsonSerializable(typeof(DebugNativePaneRow))]
[JsonSerializable(typeof(DebugNativePaneRow[]))]
[JsonSerializable(typeof(DebugBreakpointsReply))]
[JsonSerializable(typeof(DebugMarkReply))]
[JsonSerializable(typeof(DebugOutlineReply))]
[JsonSerializable(typeof(DebugAttributesReply))]
[JsonSerializable(typeof(DebugAttributesAppliedReply))]
[JsonSerializable(typeof(DebugCompileReply))]
[JsonSerializable(typeof(DebugDocumentsReply))]
[JsonSerializable(typeof(DebugEvalReply))]
[JsonSerializable(typeof(DebugAwaitReply))]
[JsonSerializable(typeof(DebugReloadReply))]
[JsonSerializable(typeof(DebugElementRow))]
[JsonSerializable(typeof(DebugBenchReply))]
[JsonSerializable(typeof(DebugDoctorReply))]
[JsonSerializable(typeof(DebugPerfReply))]
[JsonSerializable(typeof(EngineMethodCost))]
[JsonSerializable(typeof(EngineMethodCost[]))]
[JsonSerializable(typeof(EngineSlowCall))]
[JsonSerializable(typeof(EngineSlowCall[]))]
[JsonSerializable(typeof(DebugJournalReply))]
[JsonSerializable(typeof(DebugAssertReply))]
[JsonSerializable(typeof(DebugHistoryReply))]
[JsonSerializable(typeof(DebugRouteCost))]
[JsonSerializable(typeof(DebugRouteCost[]))]
[JsonSerializable(typeof(DebugAgentReply))]
[JsonSerializable(typeof(DebugAgentRouteRow))]
[JsonSerializable(typeof(DebugAgentRoutesReply))]
[JsonSerializable(typeof(DebugAgentExample))]
[JsonSerializable(typeof(DebugAgentExamplesReply))]
[JsonSerializable(typeof(Dictionary<string, string>))]
internal sealed partial class DebugJsonContext : JsonSerializerContext;
