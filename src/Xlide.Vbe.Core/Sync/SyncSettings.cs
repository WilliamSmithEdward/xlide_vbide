using System.Text.Json;
using System.Text.Json.Serialization;

namespace Xlide.Vbe.Core.Sync;

/// <summary>What one project remembers about importing and exporting.</summary>
public sealed record SyncChoice
{
    /// <summary>The folder last used, or empty when the project has never been synced.</summary>
    public string Folder { get; set; } = string.Empty;

    /// <summary>exportAll or trueUp.</summary>
    public string ExportMode { get; set; } = "exportAll";

    /// <summary>updateOnly or trueUpStandardClass.</summary>
    public string ImportMode { get; set; } = "updateOnly";

    /// <summary>
    /// The folder the Source Control pane exports to and commits from, or empty when the project
    /// is not under source control. A field of its own rather than <see cref="Folder"/>: every
    /// sync apply and every folder pick re-point that one, so one export to a scratch folder
    /// would have moved the repository.
    ///
    /// SETTABLE, NOT INIT-ONLY, and that matters: every sync.json written before this field
    /// existed lacks the key, and an init-only property makes the source generator assign its
    /// default - null - for an absent key (ProductSettings.cs explains the mechanism). With a
    /// setter the generator assigns only what the document names, so an old file reads as "not
    /// under source control", which is the truth.
    /// </summary>
    public string Repository { get; set; } = string.Empty;

    /// <summary>
    /// How module files are laid out on disk: "folders" (default, honors Rubberduck '@Folder
    /// annotations as nested subfolders) or "flat" (all files at the export root).
    /// </summary>
    public string FolderLayout { get; set; } = "folders";
}

/// <summary>
/// The folder and modes each project was last synced with, so the dialog opens where the developer
/// left it rather than asking again every time.
///
/// Kept beside the product's settings and separate from them: this grows a row per workbook a
/// developer has ever synced, and settings.json is meant to stay small enough to read by hand.
/// A project is keyed by the same id everything else uses, which for a saved workbook is its path
/// and for an unsaved one is its COM identity, so an unsaved workbook remembers nothing across a
/// restart, which is right, because it is a different project by then.
/// </summary>
public sealed record SyncSettings
{
    // A missing JSON key must keep the initializer, including the unified store's {} first run.
    public Dictionary<string, SyncChoice> Projects { get; set; } = [with(StringComparer.OrdinalIgnoreCase)];
    public static SyncSettings Empty { get; } = new();

    /// <summary>What this project remembers, or the defaults if it remembers nothing.</summary>
    public SyncChoice For(string projectId) =>
        Projects.TryGetValue(projectId, out var choice) ? choice : new SyncChoice();

    /// <summary>The same settings with one project's choice replaced.</summary>
    public SyncSettings With(string projectId, SyncChoice choice)
    {
        var projects = new Dictionary<string, SyncChoice>(StringComparer.OrdinalIgnoreCase);

        foreach (var (key, value) in Projects)
        {
            projects[key] = value;
        }

        projects[projectId] = choice;
        return new SyncSettings { Projects = projects };
    }

    /// <summary>Reads the file. Anything unreadable answers empty, because a bad file is not a bad editor.</summary>
    public static SyncSettings Parse(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return Empty;
        }

        try
        {
            var parsed = JsonSerializer.Deserialize(json, SyncSettingsContext.Default.SyncSettings);

            if (parsed?.Projects is null)
            {
                return Empty;
            }

            var projects = new Dictionary<string, SyncChoice>(StringComparer.OrdinalIgnoreCase);

            foreach (var (key, value) in parsed.Projects)
            {
                projects[key] = value ?? new SyncChoice();
            }

            return new SyncSettings { Projects = projects };
        }

        catch (JsonException)
        {
            return Empty;
        }
    }

    public string ToJson() => JsonSerializer.Serialize(this, SyncSettingsContext.Default.SyncSettings);
}

[JsonSourceGenerationOptions(WriteIndented = true)]
[JsonSerializable(typeof(SyncSettings))]
public sealed partial class SyncSettingsContext : JsonSerializerContext;
