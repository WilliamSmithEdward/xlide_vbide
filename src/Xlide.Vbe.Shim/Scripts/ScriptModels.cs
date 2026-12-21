using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Scripts;

/// <summary>One Office Script file, as the editor shows it.</summary>
/// <param name="FullName">How it is known: its name, with the OneDrive's name in front ("OneDrive - Contoso/Report") when there is more than one.</param>
/// <param name="Name">The script's name: the file name without .osts.</param>
/// <param name="Location">The OneDrive it is in.</param>
/// <param name="Body">The TypeScript, line breaks as LF.</param>
/// <param name="Description">The description Excel shows for it.</param>
/// <param name="Stamp">The file as it was read, so a save can tell that it changed on disk since.</param>
/// <param name="Modified">When the file last changed, ISO 8601.</param>
/// <param name="Refusal">Why the file could not be read as a script, when it could not.</param>
public sealed record ScriptReply(
    string FullName,
    string Name,
    string Location,
    string Body,
    string Description,
    string Stamp,
    string Modified,
    string? Refusal);

/// <summary>One folder scripts are listed from.</summary>
/// <param name="Label">How the folder is told apart: the OneDrive's name, or the folder's.</param>
/// <param name="Path">The folder.</param>
/// <param name="Exists">False for a OneDrive whose Office Scripts folder is not made yet, or an added folder that has gone.</param>
/// <param name="Added">True for a folder the developer added (and can remove).</param>
public sealed record ScriptLocationReply(
    string Label,
    string Path,
    bool Exists,
    bool Added);

/// <summary>
/// Every script, shaped as one "workbook" so the page keeps them with the same store as names
/// and Python cells.
/// </summary>
/// <param name="Folder">Where a new script goes: the first OneDrive's Office Scripts folder.</param>
/// <param name="FolderExists">False until that folder is there (Excel makes it with the first script).</param>
/// <param name="Locations">Every folder scripts are listed from, in order.</param>
public sealed record ScriptsFolderReply(
    string ProjectId,
    string Display,
    ScriptReply[] Scripts,
    string? Refusal,
    string? Folder,
    bool FolderExists,
    ScriptLocationReply[] Locations);

/// <summary>The scripts, as the page's item stores take a list.</summary>
public sealed record ScriptsListReply(
    bool Ok,
    string Host,
    ScriptsFolderReply[] Workbooks,
    string? Refusal);

/// <summary>The outcome of a change to a script, with the scripts as they now stand.</summary>
public sealed record ScriptMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Script,
    string? Detail,
    string? Refusal,
    ScriptsFolderReply? Workbook);

/// <summary>What the page sends to save a script: its code, and the stamp of the file it edited.</summary>
public sealed record ScriptWriteBody(
    string? Body,
    string? Stamp);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(ScriptReply))]
[JsonSerializable(typeof(ScriptLocationReply))]
[JsonSerializable(typeof(ScriptsFolderReply))]
[JsonSerializable(typeof(ScriptsListReply))]
[JsonSerializable(typeof(ScriptMutationReply))]
[JsonSerializable(typeof(ScriptWriteBody))]
internal sealed partial class ScriptsJsonContext : JsonSerializerContext;
