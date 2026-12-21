using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Names;

/// <summary>One defined name, as the Names editor shows it.</summary>
/// <param name="FullName">Excel's own name for it: <c>Sheet1!Total</c> for a sheet-level name.</param>
/// <param name="Name">The name without its scope.</param>
/// <param name="Scope">The sheet it belongs to, or null at workbook level.</param>
/// <param name="RefersTo">The definition, English A1, line breaks kept.</param>
/// <param name="Kind">lambda, range, constant, formula or broken.</param>
public sealed record DefinedNameReply(
    string FullName,
    string Name,
    string? Scope,
    string RefersTo,
    string Comment,
    bool Visible,
    string Kind);

/// <summary>The defined names of one open workbook.</summary>
public sealed record NamesWorkbookReply(
    string ProjectId,
    string Display,
    DefinedNameReply[] Names,
    string? Refusal);

/// <summary>Every open workbook's defined names.</summary>
public sealed record NamesListReply(
    bool Ok,
    string Host,
    NamesWorkbookReply[] Workbooks,
    string? Refusal);

/// <summary>The outcome of a change to a name, with the workbook's names as they now stand.</summary>
public sealed record NamesMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Name,
    string? NewName,
    string? Detail,
    string? Refusal,
    NamesWorkbookReply? Workbook);

/// <summary>What the page sends to change or make a name. Absent fields are left as they are.</summary>
public sealed record NamesWriteBody(
    string? Name,
    string? RefersTo,
    string? Comment,
    string? NewName);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(DefinedNameReply))]
[JsonSerializable(typeof(NamesWorkbookReply))]
[JsonSerializable(typeof(NamesListReply))]
[JsonSerializable(typeof(NamesMutationReply))]
[JsonSerializable(typeof(NamesWriteBody))]
internal sealed partial class NamesJsonContext : JsonSerializerContext;
