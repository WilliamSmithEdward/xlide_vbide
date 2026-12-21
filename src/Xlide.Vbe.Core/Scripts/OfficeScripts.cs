using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;

namespace Xlide.Vbe.Core.Scripts;

/// <summary>What an Office Script file holds that the editor shows: its code and its description.</summary>
public sealed record OfficeScriptText(string Body, string Description);

/// <summary>
/// One folder scripts are listed from: a OneDrive's Documents\Office Scripts, or one the developer
/// added (settings: officeScripts.folders).
/// </summary>
/// <param name="Path">The folder.</param>
/// <param name="Label">How it is told apart from the others: the OneDrive's name, or the folder's.</param>
/// <param name="Added">True for a folder the developer added, which they can also remove.</param>
public sealed record ScriptLocation(string Path, string Label, bool Added);

/*
 * OFFICE SCRIPTS, as files.
 *
 * Excel keeps each Office Script as one .osts file in the user's OneDrive, under
 * Documents\Office Scripts, and OneDrive syncs that folder to the PC. An .osts file is JSON: the
 * TypeScript is the "body" string, and the other properties ("version", "description",
 * "parameterInfo", "apiInfo", "noCodeMetadata", ...) are Excel's own. The editor changes the body
 * and nothing else: every other property is written back exactly as it was read, in its place,
 * so a file Excel made stays a file Excel reads.
 *
 * The scripts run only in Excel (Automate tab, Excel for the web, or Power Automate). Saving one
 * here saves the file; OneDrive carries it to the cloud, and Excel sees it from there.
 */
public static class OfficeScripts
{
    public const string Extension = ".osts";

    /// <summary>The folder Excel keeps scripts in, under the OneDrive's Documents.</summary>
    public const string FolderName = "Office Scripts";

    /// <summary>The longest script name taken: Excel's own limit on a script's name.</summary>
    public const int MaxNameLength = 128;

    /// <summary>What a new script holds: the entry point every Office Script has.</summary>
    public const string StarterBody = "function main(workbook: ExcelScript.Workbook) {\n  \n}\n";

    private static readonly JsonWriterOptions WriterOptions = new()
    {
        // Code is full of < > & and quotes; escaping them all would make the file unreadable.
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        Indented = false,
    };

    /// <summary>
    /// The body and description of an .osts file's text, or null when the text is not one: not
    /// JSON, not an object, or without a string body.
    /// </summary>
    public static OfficeScriptText? TryRead(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return null;
        }

        try
        {
            using var document = JsonDocument.Parse(json, new JsonDocumentOptions { AllowTrailingCommas = true });
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object
                || !root.TryGetProperty("body", out var body)
                || body.ValueKind != JsonValueKind.String)
            {
                return null;
            }

            var description = root.TryGetProperty("description", out var described) && described.ValueKind == JsonValueKind.String
                ? described.GetString() ?? string.Empty
                : string.Empty;
            return new OfficeScriptText(Normalize(body.GetString()), description);
        }
        catch (JsonException)
        {
            return null;
        }
    }

    /// <summary>
    /// The file's text with its body replaced and every other property kept as it was, in its
    /// place. Null when the text is not an Office Script (see <see cref="TryRead"/>).
    /// </summary>
    public static string? WithBody(string json, string body)
    {
        if (TryRead(json) is null)
        {
            return null;
        }

        using var document = JsonDocument.Parse(json, new JsonDocumentOptions { AllowTrailingCommas = true });
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer, WriterOptions))
        {
            writer.WriteStartObject();
            foreach (var property in document.RootElement.EnumerateObject())
            {
                if (property.NameEquals("body"))
                {
                    writer.WriteString("body", Normalize(body));
                }
                else
                {
                    property.WriteTo(writer);
                }
            }

            writer.WriteEndObject();
        }

        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    /// <summary>
    /// A new script's file text. The properties are the ones Excel writes for a script made in its
    /// Code Editor, with the parameter information of a main that takes only the workbook; Excel
    /// rewrites them the next time the script is saved there.
    /// </summary>
    public static string NewFile(string body)
    {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer, WriterOptions))
        {
            writer.WriteStartObject();
            writer.WriteString("version", "0.3.0");
            writer.WriteString("body", Normalize(body));
            writer.WriteString("description", string.Empty);
            writer.WriteString("noCodeMetadata", string.Empty);
            writer.WriteString("parameterInfo",
                "{\"version\":1,\"originalParameterOrder\":[],\"parameterSchema\":{\"type\":\"object\",\"default\":{},\"x-ms-visibility\":\"internal\"},"
                + "\"returnSchema\":{\"type\":\"object\",\"properties\":{}},\"signature\":{\"comment\":\"\",\"parameters\":[{\"name\":\"workbook\",\"description\":\"\"}]}}");
            writer.WriteString("apiInfo", "{\"variant\":\"synchronous\",\"variantVersion\":2}");
            writer.WriteEndObject();
        }

        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    /// <summary>Line endings as the files keep them: LF.</summary>
    public static string Normalize(string? text) => (text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');

    /// <summary>
    /// The file name for a script name, or null with the reason it cannot be one. The name is what
    /// Excel lists; the file is the name with .osts after it.
    /// </summary>
    public static string? FileNameFor(string? name, out string? refusal)
    {
        var trimmed = (name ?? string.Empty).Trim();
        if (trimmed.EndsWith(Extension, StringComparison.OrdinalIgnoreCase))
        {
            trimmed = trimmed[..^Extension.Length].TrimEnd();
        }

        if (trimmed.Length == 0)
        {
            refusal = "A script needs a name.";
            return null;
        }

        if (trimmed.Length > MaxNameLength)
        {
            refusal = $"A script's name can be at most {MaxNameLength} characters; this one is {trimmed.Length}.";
            return null;
        }

        var bad = trimmed.FirstOrDefault(c => c < ' ' || "\\/:*?\"<>|".Contains(c));
        if (bad != default)
        {
            refusal = $"A script's name cannot hold '{(bad < ' ' ? "a control character" : bad.ToString())}': it is a file name, and Windows refuses \\ / : * ? \" < > |.";
            return null;
        }

        if (trimmed.EndsWith('.') || trimmed.StartsWith("~$", StringComparison.Ordinal))
        {
            refusal = "A script's name cannot end with a dot or start with ~$.";
            return null;
        }

        var stem = trimmed.Split('.')[0].ToUpperInvariant();
        if (stem is "CON" or "PRN" or "AUX" or "NUL"
            || (stem.Length == 4 && (stem.StartsWith("COM", StringComparison.Ordinal) || stem.StartsWith("LPT", StringComparison.Ordinal)) && char.IsAsciiDigit(stem[3])))
        {
            refusal = $"'{trimmed}' is a name Windows keeps for a device.";
            return null;
        }

        refusal = null;
        return trimmed + Extension;
    }

    /// <summary>The script name a file name stands for: the name without .osts.</summary>
    public static string NameOf(string fileName) =>
        fileName.EndsWith(Extension, StringComparison.OrdinalIgnoreCase) ? fileName[..^Extension.Length] : fileName;

    /// <summary>
    /// The Office Scripts folders of the given OneDrive roots, in order, without repeats:
    /// root\Documents\Office Scripts, where Excel keeps them. A root is listed whether or not the
    /// folder exists yet, so the first can be where a first script is made.
    /// </summary>
    public static IReadOnlyList<string> FoldersUnder(IEnumerable<string?> oneDriveRoots)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var folders = new List<string>();
        foreach (var root in oneDriveRoots)
        {
            if (string.IsNullOrWhiteSpace(root))
            {
                continue;
            }

            var folder = Path.Combine(root.Trim().TrimEnd('\\', '/'), "Documents", FolderName);
            if (seen.Add(Path.GetFullPath(folder)))
            {
                folders.Add(folder);
            }
        }

        return folders;
    }

    /// <summary>
    /// Every folder scripts are listed from, in order: each OneDrive's Office Scripts folder, then
    /// the added folders. A folder named twice (an added folder that is a OneDrive's own) is
    /// listed once, as the OneDrive's. Labels are unique, because a script's full name is its
    /// folder's label and its name when there is more than one folder.
    /// </summary>
    public static IReadOnlyList<ScriptLocation> Locations(IEnumerable<string?> oneDriveRoots, IEnumerable<string?> addedFolders)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var labels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var locations = new List<ScriptLocation>();

        void Add(string folder, string label, bool added)
        {
            string key;
            try
            {
                key = Path.GetFullPath(folder).TrimEnd('\\', '/');
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
            {
                return;
            }

            if (!seen.Add(key))
            {
                return;
            }

            var unique = label;
            for (var n = 2; !labels.Add(unique); n++)
            {
                unique = $"{label} ({n})";
            }

            locations.Add(new ScriptLocation(folder, unique, added));
        }

        foreach (var folder in FoldersUnder(oneDriveRoots))
        {
            Add(folder, LabelOf(folder), added: false);
        }

        foreach (var raw in addedFolders)
        {
            if (string.IsNullOrWhiteSpace(raw))
            {
                continue;
            }

            var folder = raw.Trim();
            Add(folder, AddedLabelOf(folder), added: true);
        }

        return locations;
    }

    /// <summary>
    /// An added folder's label: its own name ("Scripts"), or for a folder named like Excel's own
    /// ("Office Scripts"), its parent's name with it ("Excel - Office Scripts"), and a drive
    /// root's letter ("D:"). Never with a slash, which separates the label from a script's name.
    /// </summary>
    public static string AddedLabelOf(string folder)
    {
        var trimmed = folder.Trim().TrimEnd('\\', '/');
        var leaf = Path.GetFileName(trimmed);
        if (string.IsNullOrEmpty(leaf))
        {
            return trimmed.Length > 0 ? trimmed : folder;
        }

        if (string.Equals(leaf, FolderName, StringComparison.OrdinalIgnoreCase)
            && Path.GetFileName(Path.GetDirectoryName(trimmed) ?? string.Empty) is { Length: > 0 } parent)
        {
            return $"{parent} - {leaf}";
        }

        return leaf;
    }

    /// <summary>
    /// How a folder is told apart when there is more than one OneDrive: the OneDrive's own
    /// folder name ("OneDrive", "OneDrive - Contoso").
    /// </summary>
    public static string LabelOf(string scriptsFolder)
    {
        var documents = Path.GetDirectoryName(scriptsFolder.TrimEnd('\\', '/'));
        var root = documents is null ? null : Path.GetDirectoryName(documents);
        return root is null ? scriptsFolder : Path.GetFileName(root);
    }

    /// <summary>
    /// A stamp for a file as it is on disk, so a save can tell that someone else (OneDrive's sync,
    /// Excel, another editor) changed it after it was read.
    /// </summary>
    public static string Stamp(DateTime lastWriteUtc, long length) =>
        $"{lastWriteUtc.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture)}:{length.ToString(System.Globalization.CultureInfo.InvariantCulture)}";
}
