using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Library;

/// <summary>One item of the code library, as the editor shows it.</summary>
/// <param name="FullName">How its tab knows it: its kind's label and its name ("VBA/Tools").</param>
/// <param name="Versions">How many earlier texts the library keeps for it.</param>
public sealed record LibraryItemReply(
    string FullName,
    long Id,
    string Kind,
    string Name,
    string Content,
    string Description,
    string Source,
    string Created,
    string Modified,
    int Versions);

/// <summary>The whole library, shaped as one "workbook" so the page keeps it with its other item stores.</summary>
/// <param name="Path">The database file.</param>
public sealed record LibraryFolderReply(
    string ProjectId,
    string Display,
    LibraryItemReply[] Items,
    string? Refusal,
    string? Path);

public sealed record LibraryListReply(
    bool Ok,
    string Host,
    LibraryFolderReply[] Workbooks,
    string? Refusal);

/// <summary>The outcome of a change to the library, with the library as it now stands.</summary>
/// <param name="Item">The item's full name after the change.</param>
/// <param name="Module">For an insert: the module made in the workbook.</param>
public sealed record LibraryMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Item,
    string? Detail,
    string? Refusal,
    LibraryFolderReply? Workbook,
    string? Module = null);

/// <summary>What the page sends to put code into the library.</summary>
public sealed record LibraryWriteBody(
    string? Kind,
    string? Name,
    string? Content,
    string? Description,
    string? Source);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(LibraryItemReply))]
[JsonSerializable(typeof(LibraryFolderReply))]
[JsonSerializable(typeof(LibraryListReply))]
[JsonSerializable(typeof(LibraryMutationReply))]
[JsonSerializable(typeof(LibraryWriteBody))]
internal sealed partial class LibraryJsonContext : JsonSerializerContext;
