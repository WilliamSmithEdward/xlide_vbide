using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Ribbon;

/// <summary>A picture a custom UI part uses.</summary>
/// <param name="Id">The name the XML uses for it: <c>image="Id"</c>.</param>
/// <param name="File">Where it is in the package: customUI/images/logo.png.</param>
/// <param name="Size">Its size in bytes.</param>
/// <param name="DataUrl">The picture as a data: URL for the Explorer's thumbnail; null for one too large to send.</param>
public sealed record RibbonImageReply(string Id, string File, long Size, string? DataUrl);

/// <summary>One custom UI part of a workbook.</summary>
/// <param name="FullName">The editor's name for it: customUI14.xml or customUI.xml.</param>
/// <param name="Kind">"2010" or "2007": the Office version that reads it.</param>
/// <param name="Text">Its XML.</param>
/// <param name="Hash">What the text was when read, for a write to check nothing changed it since.</param>
/// <param name="Images">Its pictures.</param>
public sealed record RibbonPartReply(string FullName, string Kind, string Text, string Hash, RibbonImageReply[] Images);

/// <summary>The custom UI of one open workbook.</summary>
/// <param name="ProjectId">The project's identity.</param>
/// <param name="Display">The project's name in the tree.</param>
/// <param name="Path">The workbook's file on this PC, or null when it has none yet.</param>
/// <param name="Parts">Its custom UI parts, 2010 first.</param>
/// <param name="Refusal">Why the parts could not be read, when they could not.</param>
/// <param name="Note">Why this workbook cannot take a custom ribbon (unsaved, or an .xls), when it cannot.</param>
/// <param name="IsAddIn">True for an add-in (.xlam), which has no window of its own.</param>
public sealed record RibbonWorkbookReply(
    string ProjectId,
    string Display,
    string? Path,
    RibbonPartReply[] Parts,
    string? Refusal,
    string? Note,
    bool IsAddIn);

/// <summary>Every open workbook's custom UI.</summary>
public sealed record RibbonListReply(
    bool Ok,
    string Host,
    RibbonWorkbookReply[] Workbooks,
    string? Refusal);

/// <summary>The answer to a change.</summary>
/// <param name="Module">For callbacks: the module the stubs went into.</param>
public sealed record RibbonMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Part,
    string? Detail,
    string? Refusal,
    RibbonWorkbookReply? Workbook,
    string? Module = null);

/// <summary>A picture to add: its bytes in base64.</summary>
public sealed record RibbonImageAddBody(string? Part, string? Id, string? Extension, string? Data);

/// <summary>A picture to remove, or to rename to <see cref="NewId"/>.</summary>
public sealed record RibbonImageRefBody(string? Part, string? Id, string? NewId);

/// <summary>
/// Everything the page has changed in one workbook's custom UI, applied together because each
/// apply costs the workbook a close and an open.
/// </summary>
/// <param name="Texts">Parts to write, by name.</param>
/// <param name="RemoveParts">Parts to remove, by name.</param>
/// <param name="Base">The hash each part had when the page read it; "" for a part that did not exist.</param>
public sealed record RibbonApplyBody(
    Dictionary<string, string>? Texts,
    string[]? RemoveParts,
    RibbonImageAddBody[]? AddImages,
    RibbonImageRefBody[]? RemoveImages,
    RibbonImageRefBody[]? RenameImages,
    Dictionary<string, string>? Base);

/// <summary>One callback procedure to put in the workbook.</summary>
public sealed record RibbonCallbackStub(string? Name, string? Code);

/// <summary>The callbacks a part names, as VBA, to add to a module of the workbook.</summary>
public sealed record RibbonCallbacksBody(string? Module, RibbonCallbackStub[]? Stubs);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(RibbonListReply))]
[JsonSerializable(typeof(RibbonMutationReply))]
[JsonSerializable(typeof(RibbonApplyBody))]
[JsonSerializable(typeof(RibbonCallbacksBody))]
internal sealed partial class RibbonJsonContext : JsonSerializerContext;
