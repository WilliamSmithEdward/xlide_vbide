using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace Xlide.Vbe.Core.Ribbon;

/// <summary>Which custom UI part: the Office 2010+ one (customUI14.xml) or the Office 2007 one (customUI.xml).</summary>
public enum RibbonPartKind
{
    /// <summary>customUI14.xml: the ribbon, Backstage and context menus, read by Office 2010 and later.</summary>
    Office2010,

    /// <summary>customUI.xml: the Office 2007 ribbon. Later versions read it only when there is no 2010 part.</summary>
    Office2007,
}

/// <summary>A picture a custom UI part uses: <c>image="Id"</c> in its XML.</summary>
/// <param name="Id">The relationship id, which is the name the XML uses for it.</param>
/// <param name="Path">Where it is in the package, without a leading slash: customUI/images/logo.png.</param>
/// <param name="Bytes">The picture.</param>
public sealed record RibbonImage(string Id, string Path, byte[] Bytes);

/// <summary>One custom UI part of a package.</summary>
/// <param name="Kind">Which part it is.</param>
/// <param name="Path">Where it is in the package, without a leading slash.</param>
/// <param name="Text">Its XML, as text.</param>
/// <param name="Images">The pictures related to it.</param>
public sealed record RibbonPart(RibbonPartKind Kind, string Path, string Text, IReadOnlyList<RibbonImage> Images)
{
    /// <summary>The name the editor knows the part by: customUI14.xml or customUI.xml, whatever its path.</summary>
    public string Name => RibbonPackage.NameOf(Kind);
}

/// <summary>A picture to add to a part.</summary>
/// <param name="Part">The part's name (customUI14.xml or customUI.xml).</param>
/// <param name="Id">The name the XML will use for it.</param>
/// <param name="Extension">Its kind, as a file extension: png, jpg, gif, bmp or ico.</param>
/// <param name="Bytes">The picture.</param>
public sealed record RibbonImageAdd(string Part, string Id, string Extension, byte[] Bytes);

/// <summary>A picture of a part, named: to remove it, or to rename it to <see cref="NewId"/>.</summary>
public sealed record RibbonImageRef(string Part, string Id, string? NewId = null);

/// <summary>
/// What to change in a package's custom UI, applied together. A part named in
/// <see cref="Texts"/> is written, made when it does not exist; one in <see cref="RemoveParts"/>
/// goes with its pictures.
/// </summary>
public sealed record RibbonChanges(
    IReadOnlyDictionary<string, string> Texts,
    IReadOnlyList<string> RemoveParts,
    IReadOnlyList<RibbonImageAdd> AddImages,
    IReadOnlyList<RibbonImageRef> RemoveImages,
    IReadOnlyList<RibbonImageRef> RenameImages)
{
    /// <summary>No change at all.</summary>
    public static RibbonChanges None { get; } = new(new Dictionary<string, string>(), [], [], [], []);

    /// <summary>True when there is nothing to write.</summary>
    public bool IsEmpty =>
        Texts.Count == 0 && RemoveParts.Count == 0 && AddImages.Count == 0 && RemoveImages.Count == 0 && RenameImages.Count == 0;
}

/// <summary>A change the package cannot take, said in words for the developer.</summary>
public sealed class RibbonPackageException(string message) : Exception(message);

/// <summary>
/// THE CUSTOM UI OF AN OFFICE FILE: the ribbon XML parts inside an .xlsm, .xlam, .docm, .pptm or
/// any other Open XML package, and the pictures they use - what the Office RibbonX Editor edits.
///
/// A package is a ZIP of parts tied together by relationships. The custom UI is not reachable
/// from the object model at all: Office reads the parts when it opens the file and never writes
/// them, and it keeps them as they are when it saves. So they are read and written here, in the
/// file, and the application has to open the file again to show a change.
///
///   _rels/.rels                           the package's relationships: one of type
///                                         .../2007/relationships/ui/extensibility names the
///                                         2010 part, .../2006/... the 2007 one
///   customUI/customUI14.xml               the parts (the paths are only conventions: the
///   customUI/customUI.xml                 relationship is what says where a part is)
///   customUI/_rels/customUI14.xml.rels    a part's pictures: an image relationship whose Id is
///   customUI/images/logo.png              the name <c>image="logo"</c> uses
///   [Content_Types].xml                   what each part is; an .xml or .png nobody declared
///                                         makes the whole file unreadable to Office
///
/// A WRITE NEVER LEAVES THE FILE HALF DONE: the change is made in a copy beside it, and the copy
/// replaces the file only when every part of it was written.
/// </summary>
public static class RibbonPackage
{
    /// <summary>The name of the Office 2010+ part.</summary>
    public const string Name2010 = "customUI14.xml";

    /// <summary>The name of the Office 2007 part.</summary>
    public const string Name2007 = "customUI.xml";

    /// <summary>The XML namespace of an Office 2010+ part's elements.</summary>
    public const string Namespace2010 = "http://schemas.microsoft.com/office/2009/07/customui";

    /// <summary>The XML namespace of an Office 2007 part's elements.</summary>
    public const string Namespace2007 = "http://schemas.microsoft.com/office/2006/01/customui";

    /// <summary>The relationship type that names the Office 2010+ part.</summary>
    public const string Relationship2010 = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility";

    /// <summary>The relationship type that names the Office 2007 part.</summary>
    public const string Relationship2007 = "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility";

    /// <summary>The relationship type of a picture.</summary>
    public const string ImageRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

    private const string RelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ContentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    private const string ContentTypesPath = "[Content_Types].xml";
    private const string PackageRelsPath = "_rels/.rels";

    /// <summary>A ceiling on any one part read, so a corrupt or hostile file cannot ask for the machine.</summary>
    private const long MostPartBytes = 32 * 1024 * 1024;

    /// <summary>
    /// How every XML here is read: no document type at all. Office's own parts never carry one,
    /// and refusing it is what keeps an entity from fetching a file or expanding without end.
    /// </summary>
    private static readonly XmlReaderSettings SafeSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
    };

    /// <summary>The picture kinds Office shows on a ribbon, by extension, with their content types.</summary>
    private static readonly Dictionary<string, string> ImageTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        ["png"] = "image/png",
        ["jpg"] = "image/jpeg",
        ["jpeg"] = "image/jpeg",
        ["gif"] = "image/gif",
        ["bmp"] = "image/bmp",
        ["ico"] = "image/x-icon",
    };

    /// <summary>The Open XML extensions: files that are packages and can carry custom UI.</summary>
    private static readonly HashSet<string> PackageExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".xlam",
        ".docx", ".docm", ".dotx", ".dotm",
        ".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm", ".ppam",
        ".vsdx", ".vsdm", ".vstx", ".vstm",
    };

    /// <summary>The picture extensions a ribbon can use.</summary>
    public static IReadOnlyCollection<string> ImageExtensions => ImageTypes.Keys;

    /// <summary>The editor's name for a kind of part.</summary>
    public static string NameOf(RibbonPartKind kind) => kind == RibbonPartKind.Office2010 ? Name2010 : Name2007;

    /// <summary>The kind a part name means, or null for a name that is neither.</summary>
    public static RibbonPartKind? KindOf(string? name) =>
        string.Equals(name, Name2010, StringComparison.OrdinalIgnoreCase) ? RibbonPartKind.Office2010
        : string.Equals(name, Name2007, StringComparison.OrdinalIgnoreCase) ? RibbonPartKind.Office2007
        : null;

    /// <summary>The namespace a part's root element is in.</summary>
    public static string NamespaceOf(RibbonPartKind kind) => kind == RibbonPartKind.Office2010 ? Namespace2010 : Namespace2007;

    private static string RelationshipOf(RibbonPartKind kind) => kind == RibbonPartKind.Office2010 ? Relationship2010 : Relationship2007;

    /// <summary>
    /// Whether a file of this name is an Open XML package, which is what can hold custom UI. An
    /// .xls, .doc or .ppt is a compound file and cannot.
    /// </summary>
    public static bool CanHoldCustomUI(string path) => PackageExtensions.Contains(Path.GetExtension(path));

    /// <summary>
    /// Whether an id can name a picture: it is a relationship id, which XML requires to be a name
    /// (a letter or underscore, then letters, digits, underscores, hyphens and dots).
    /// </summary>
    public static bool IsValidImageId(string? id)
    {
        if (string.IsNullOrEmpty(id) || id.Length > 255)
        {
            return false;
        }

        if (!(char.IsAsciiLetter(id[0]) || id[0] == '_'))
        {
            return false;
        }

        foreach (var c in id)
        {
            if (!(char.IsAsciiLetterOrDigit(c) || c is '_' or '-' or '.'))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// The custom UI parts of a package, 2010 first. Opened read-only and SHARED, because the
    /// application has the file open while it is read.
    /// </summary>
    public static IReadOnlyList<RibbonPart> Read(string path)
    {
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return Read(file);
    }

    /// <summary>The custom UI parts of a package held in a stream.</summary>
    public static IReadOnlyList<RibbonPart> Read(Stream package)
    {
        ZipArchive zip;
        try
        {
            zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        }
        catch (InvalidDataException)
        {
            throw new RibbonPackageException("The file is not an Open XML package (a .xlsm, .xlam, .docm, .pptm and the like), so it cannot hold a custom ribbon.");
        }

        using (zip)
        {
            var parts = new List<RibbonPart>();
            var rels = LoadXml(zip, PackageRelsPath)
                ?? throw new RibbonPackageException("The file has no package relationships (_rels/.rels), so it is not an Office document.");
            foreach (var kind in new[] { RibbonPartKind.Office2010, RibbonPartKind.Office2007 })
            {
                var target = FindRelationship(rels, RelationshipOf(kind))?.Attribute("Target")?.Value;
                if (target is null)
                {
                    continue;
                }

                var partPath = Resolve(string.Empty, target);
                var entry = FindEntry(zip, partPath);
                if (entry is null)
                {
                    continue;
                }

                var text = ReadText(entry);
                parts.Add(new RibbonPart(kind, entry.FullName, text, ReadImages(zip, entry.FullName)));
            }

            return parts;
        }
    }

    private static List<RibbonImage> ReadImages(ZipArchive zip, string partPath)
    {
        var images = new List<RibbonImage>();
        var rels = LoadXml(zip, RelsPathOf(partPath));
        if (rels is null)
        {
            return images;
        }

        foreach (var relationship in Relationships(rels))
        {
            if (!string.Equals(relationship.Attribute("Type")?.Value, ImageRelationship, StringComparison.Ordinal)
                || relationship.Attribute("Id")?.Value is not { Length: > 0 } id
                || relationship.Attribute("Target")?.Value is not { Length: > 0 } target)
            {
                continue;
            }

            var entry = FindEntry(zip, Resolve(DirectoryOf(partPath), target));
            if (entry is null || entry.Length > MostPartBytes)
            {
                continue;
            }

            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            images.Add(new RibbonImage(id, entry.FullName, buffer.ToArray()));
        }

        return images;
    }

    /// <summary>
    /// Checks that a part's text is something Office will read: well-formed XML whose root is a
    /// customUI element. Null when it is; otherwise why not, in words. The rest - which elements,
    /// which attributes - is for the editor to point out, not for this to refuse: Office itself
    /// ignores what it does not know rather than failing the file.
    /// </summary>
    public static string? CheckText(string name, string text)
    {
        XDocument document;
        try
        {
            using var reader = XmlReader.Create(new StringReader(text), SafeSettings);
            document = XDocument.Load(reader, LoadOptions.SetLineInfo);
        }
        catch (XmlException ex)
        {
            return $"{name} is not well-formed XML: {ex.Message}";
        }

        var root = document.Root;
        if (root is null || !string.Equals(root.Name.LocalName, "customUI", StringComparison.Ordinal))
        {
            return $"{name} must start with a <customUI> element; it starts with <{root?.Name.LocalName}>.";
        }

        if (root.Name.NamespaceName is not (Namespace2010 or Namespace2007))
        {
            return $"{name}'s <customUI> is not in a custom UI namespace (xmlns=\"{Namespace2010}\"), so Office would not read it.";
        }

        return null;
    }

    /// <summary>
    /// Applies changes to the file, through a copy beside it that replaces it only when done. The
    /// file must not be open in an application that holds it locked.
    /// </summary>
    public static void Write(string path, RibbonChanges changes)
    {
        ArgumentNullException.ThrowIfNull(changes);
        if (changes.IsEmpty)
        {
            return;
        }

        var folder = Path.GetDirectoryName(Path.GetFullPath(path)) ?? ".";
        var temp = Path.Combine(folder, "~$xlide-" + Guid.NewGuid().ToString("N")[..12] + Path.GetExtension(path));
        try
        {
            File.Copy(path, temp, overwrite: false);
            File.SetAttributes(temp, FileAttributes.Normal);
            using (var file = new FileStream(temp, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                Write(file, changes);
            }

            File.Move(temp, path, overwrite: true);
        }
        finally
        {
            if (File.Exists(temp))
            {
                File.Delete(temp);
            }
        }
    }

    /// <summary>Applies changes to a package held in a read-write stream.</summary>
    public static void Write(Stream package, RibbonChanges changes)
    {
        ArgumentNullException.ThrowIfNull(changes);
        foreach (var (name, text) in changes.Texts)
        {
            if (KindOf(name) is null)
            {
                throw new RibbonPackageException($"'{name}' is not a custom UI part; the parts are {Name2010} and {Name2007}.");
            }

            if (CheckText(name, text) is { } refusal)
            {
                throw new RibbonPackageException(refusal);
            }
        }

        ZipArchive zip;
        try
        {
            zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true);
        }
        catch (InvalidDataException)
        {
            throw new RibbonPackageException("The file is not an Open XML package, so it cannot hold a custom ribbon.");
        }

        using (zip)
        {
            var rels = LoadXml(zip, PackageRelsPath)
                ?? throw new RibbonPackageException("The file has no package relationships (_rels/.rels), so it is not an Office document.");
            var types = LoadXml(zip, ContentTypesPath)
                ?? throw new RibbonPackageException("The file has no [Content_Types].xml, so it is not an Office document.");
            var partRels = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);

            XDocument PartRels(string partPath)
            {
                var relsPath = RelsPathOf(partPath);
                if (!partRels.TryGetValue(relsPath, out var document))
                {
                    document = LoadXml(zip, relsPath) ?? new XDocument(new XElement(XName.Get("Relationships", RelationshipsNamespace)));
                    partRels[relsPath] = document;
                }

                return document;
            }

            string? PartPathOf(RibbonPartKind kind)
            {
                var target = FindRelationship(rels, RelationshipOf(kind))?.Attribute("Target")?.Value;
                if (target is null)
                {
                    return null;
                }

                var resolved = Resolve(string.Empty, target);
                return FindEntry(zip, resolved)?.FullName ?? resolved;
            }

            // Parts removed first, so a part both removed and written is made again from nothing.
            foreach (var name in changes.RemoveParts)
            {
                var kind = KindOf(name) ?? throw new RibbonPackageException($"'{name}' is not a custom UI part.");
                var relationship = FindRelationship(rels, RelationshipOf(kind));
                var partPath = PartPathOf(kind);
                relationship?.Remove();
                if (partPath is null)
                {
                    continue;
                }

                var relsPath = RelsPathOf(partPath);
                var images = (partRels.TryGetValue(relsPath, out var held) ? held : LoadXml(zip, relsPath)) is { } partRelsDoc
                    ? Relationships(partRelsDoc)
                        .Where(r => string.Equals(r.Attribute("Type")?.Value, ImageRelationship, StringComparison.Ordinal))
                        .Select(r => Resolve(DirectoryOf(partPath), r.Attribute("Target")?.Value ?? string.Empty))
                        .ToList()
                    : [];
                partRels.Remove(relsPath);
                DeleteEntry(zip, relsPath);
                DeleteEntry(zip, partPath);
                RemoveOverride(types, partPath);

                // A picture another part still uses stays.
                foreach (var image in images)
                {
                    if (!IsTargetedByAnyPart(zip, rels, partRels, image, exceptPart: partPath))
                    {
                        DeleteEntry(zip, image);
                    }
                }
            }

            foreach (var (name, text) in changes.Texts)
            {
                var kind = KindOf(name)!.Value;
                var partPath = PartPathOf(kind);
                if (partPath is null)
                {
                    partPath = "customUI/" + name;
                    var relationships = rels.Root!;
                    relationships.Add(new XElement(
                        XName.Get("Relationship", RelationshipsNamespace),
                        new XAttribute("Id", UniqueId(rels, "rIdXlide")),
                        new XAttribute("Type", RelationshipOf(kind)),
                        new XAttribute("Target", partPath)));
                }

                WriteEntry(zip, partPath, new UTF8Encoding(false).GetBytes(text));
                EnsureContentType(types, partPath, "xml", "application/xml");
            }

            foreach (var rename in changes.RenameImages)
            {
                var partPath = ExistingPart(rename.Part);
                var document = PartRels(partPath);
                var relationship = FindImage(document, rename.Id)
                    ?? throw new RibbonPackageException($"{rename.Part} has no picture called '{rename.Id}'.");
                if (!IsValidImageId(rename.NewId))
                {
                    throw new RibbonPackageException($"'{rename.NewId}' cannot name a picture: use letters, digits and underscores, starting with a letter.");
                }

                if (!string.Equals(rename.Id, rename.NewId, StringComparison.Ordinal)
                    && Relationships(document).Any(r => string.Equals(r.Attribute("Id")?.Value, rename.NewId, StringComparison.OrdinalIgnoreCase)))
                {
                    throw new RibbonPackageException($"{rename.Part} already has a picture called '{rename.NewId}'.");
                }

                relationship.SetAttributeValue("Id", rename.NewId);
            }

            foreach (var remove in changes.RemoveImages)
            {
                var partPath = ExistingPart(remove.Part);
                var document = PartRels(partPath);
                var relationship = FindImage(document, remove.Id)
                    ?? throw new RibbonPackageException($"{remove.Part} has no picture called '{remove.Id}'.");
                var image = Resolve(DirectoryOf(partPath), relationship.Attribute("Target")?.Value ?? string.Empty);
                relationship.Remove();
                if (!IsTargetedByAnyPart(zip, rels, partRels, image, exceptPart: null))
                {
                    DeleteEntry(zip, image);
                }
            }

            foreach (var add in changes.AddImages)
            {
                var partPath = ExistingPart(add.Part);
                var extension = add.Extension.TrimStart('.').ToLowerInvariant();
                if (!ImageTypes.TryGetValue(extension, out var contentType))
                {
                    throw new RibbonPackageException($"A .{extension} picture cannot go on a ribbon; use .png, .jpg, .gif, .bmp or .ico.");
                }

                if (!IsValidImageId(add.Id))
                {
                    throw new RibbonPackageException($"'{add.Id}' cannot name a picture: use letters, digits and underscores, starting with a letter.");
                }

                var document = PartRels(partPath);
                if (Relationships(document).Any(r => string.Equals(r.Attribute("Id")?.Value, add.Id, StringComparison.OrdinalIgnoreCase)))
                {
                    throw new RibbonPackageException($"{add.Part} already has a picture called '{add.Id}'.");
                }

                // images/logo.png beside the part, numbered when another file has the name.
                var directory = DirectoryOf(partPath);
                var fileName = add.Id + "." + extension;
                for (var n = 2; FindEntry(zip, Combine(directory, "images/" + fileName)) is not null; n++)
                {
                    fileName = $"{add.Id}{n}.{extension}";
                }

                var imagePath = Combine(directory, "images/" + fileName);
                WriteEntry(zip, imagePath, add.Bytes);
                EnsureContentType(types, imagePath, extension, contentType);
                document.Root!.Add(new XElement(
                    XName.Get("Relationship", RelationshipsNamespace),
                    new XAttribute("Id", add.Id),
                    new XAttribute("Type", ImageRelationship),
                    new XAttribute("Target", "images/" + fileName)));
            }

            foreach (var (relsPath, document) in partRels)
            {
                if (Relationships(document).Any())
                {
                    WriteEntry(zip, relsPath, Serialize(document));
                }
                else
                {
                    DeleteEntry(zip, relsPath);
                }
            }

            WriteEntry(zip, PackageRelsPath, Serialize(rels));
            WriteEntry(zip, ContentTypesPath, Serialize(types));

            string ExistingPart(string name)
            {
                var kind = KindOf(name) ?? throw new RibbonPackageException($"'{name}' is not a custom UI part.");
                var partPath = PartPathOf(kind);
                return partPath is not null && FindEntry(zip, partPath) is not null
                    ? partPath
                    : throw new RibbonPackageException($"There is no {name} to put a picture in. Add the part first.");
            }
        }
    }

    private static bool IsTargetedByAnyPart(
        ZipArchive zip, XDocument rels, Dictionary<string, XDocument> partRels, string image, string? exceptPart)
    {
        foreach (var kind in new[] { RibbonPartKind.Office2010, RibbonPartKind.Office2007 })
        {
            var target = FindRelationship(rels, RelationshipOf(kind))?.Attribute("Target")?.Value;
            if (target is null)
            {
                continue;
            }

            var partPath = FindEntry(zip, Resolve(string.Empty, target))?.FullName;
            if (partPath is null || string.Equals(partPath, exceptPart, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var relsPath = RelsPathOf(partPath);
            var document = partRels.TryGetValue(relsPath, out var held) ? held : LoadXml(zip, relsPath);
            if (document is not null && Relationships(document).Any(r =>
                    string.Equals(r.Attribute("Type")?.Value, ImageRelationship, StringComparison.Ordinal)
                    && string.Equals(Resolve(DirectoryOf(partPath), r.Attribute("Target")?.Value ?? string.Empty), image, StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }
        }

        return false;
    }

    private static XElement? FindImage(XDocument document, string id) =>
        Relationships(document).FirstOrDefault(r =>
            string.Equals(r.Attribute("Type")?.Value, ImageRelationship, StringComparison.Ordinal)
            && string.Equals(r.Attribute("Id")?.Value, id, StringComparison.Ordinal));

    private static IEnumerable<XElement> Relationships(XDocument document) =>
        document.Root?.Elements(XName.Get("Relationship", RelationshipsNamespace)) ?? [];

    private static XElement? FindRelationship(XDocument rels, string type) =>
        Relationships(rels).FirstOrDefault(r => string.Equals(r.Attribute("Type")?.Value, type, StringComparison.Ordinal));

    private static string UniqueId(XDocument document, string stem)
    {
        var taken = Relationships(document).Select(r => r.Attribute("Id")?.Value).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var n = 1; ; n++)
        {
            var candidate = stem + n.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (!taken.Contains(candidate))
            {
                return candidate;
            }
        }
    }

    /// <summary>Declares what a part is: by its extension when that is declared already, else by its name.</summary>
    private static void EnsureContentType(XDocument types, string partPath, string extension, string contentType)
    {
        var root = types.Root!;
        var defaults = root.Elements(XName.Get("Default", ContentTypesNamespace));
        if (defaults.Any(d => string.Equals(d.Attribute("Extension")?.Value, extension, StringComparison.OrdinalIgnoreCase)))
        {
            return;
        }

        var partName = "/" + partPath;
        var overrides = root.Elements(XName.Get("Override", ContentTypesNamespace));
        if (overrides.Any(o => string.Equals(o.Attribute("PartName")?.Value, partName, StringComparison.OrdinalIgnoreCase)))
        {
            return;
        }

        if (extension != "xml")
        {
            // A picture kind is declared once for the package, as Office itself declares them.
            root.AddFirst(new XElement(
                XName.Get("Default", ContentTypesNamespace),
                new XAttribute("Extension", extension),
                new XAttribute("ContentType", contentType)));
            return;
        }

        root.Add(new XElement(
            XName.Get("Override", ContentTypesNamespace),
            new XAttribute("PartName", partName),
            new XAttribute("ContentType", contentType)));
    }

    private static void RemoveOverride(XDocument types, string partPath)
    {
        var partName = "/" + partPath;
        types.Root?.Elements(XName.Get("Override", ContentTypesNamespace))
            .Where(o => string.Equals(o.Attribute("PartName")?.Value, partName, StringComparison.OrdinalIgnoreCase))
            .Remove();
    }

    private static string RelsPathOf(string partPath)
    {
        var directory = DirectoryOf(partPath);
        var file = partPath[(partPath.LastIndexOf('/') + 1)..];
        return (directory.Length == 0 ? string.Empty : directory + "/") + "_rels/" + file + ".rels";
    }

    private static string DirectoryOf(string partPath)
    {
        var slash = partPath.LastIndexOf('/');
        return slash < 0 ? string.Empty : partPath[..slash];
    }

    private static string Combine(string directory, string relative) =>
        directory.Length == 0 ? relative : directory + "/" + relative;

    /// <summary>A relationship target as a path in the package: relative to the source's folder unless it starts with a slash.</summary>
    private static string Resolve(string sourceDirectory, string target)
    {
        target = target.Replace('\\', '/');
        var segments = new List<string>();
        if (!target.StartsWith('/') && sourceDirectory.Length > 0)
        {
            segments.AddRange(sourceDirectory.Split('/', StringSplitOptions.RemoveEmptyEntries));
        }

        foreach (var segment in target.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (segment == ".")
            {
                continue;
            }

            if (segment == "..")
            {
                if (segments.Count > 0)
                {
                    segments.RemoveAt(segments.Count - 1);
                }

                continue;
            }

            segments.Add(Uri.UnescapeDataString(segment));
        }

        return string.Join('/', segments);
    }

    /// <summary>An entry by its path, case-insensitively: package part names are.</summary>
    private static ZipArchiveEntry? FindEntry(ZipArchive zip, string path)
    {
        var exact = zip.GetEntry(path);
        if (exact is not null)
        {
            return exact;
        }

        foreach (var entry in zip.Entries)
        {
            if (string.Equals(entry.FullName, path, StringComparison.OrdinalIgnoreCase))
            {
                return entry;
            }
        }

        return null;
    }

    private static void DeleteEntry(ZipArchive zip, string path) => FindEntry(zip, path)?.Delete();

    private static void WriteEntry(ZipArchive zip, string path, byte[] bytes)
    {
        var existing = FindEntry(zip, path);
        var name = existing?.FullName ?? path;
        existing?.Delete();
        var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
        using var stream = entry.Open();
        stream.Write(bytes);
    }

    private static string ReadText(ZipArchiveEntry entry)
    {
        if (entry.Length > MostPartBytes)
        {
            throw new RibbonPackageException($"{entry.FullName} is {entry.Length:N0} bytes, too large to be a custom UI part.");
        }

        using var stream = entry.Open();
        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return reader.ReadToEnd();
    }

    private static XDocument? LoadXml(ZipArchive zip, string path)
    {
        var entry = FindEntry(zip, path);
        if (entry is null)
        {
            return null;
        }

        if (entry.Length > MostPartBytes)
        {
            throw new RibbonPackageException($"{entry.FullName} is too large to read.");
        }

        using var stream = entry.Open();
        try
        {
            using var reader = XmlReader.Create(stream, SafeSettings);
            return XDocument.Load(reader);
        }
        catch (XmlException ex)
        {
            throw new RibbonPackageException($"{entry.FullName} in the file is not readable XML: {ex.Message}");
        }
    }

    private static byte[] Serialize(XDocument document)
    {
        using var buffer = new MemoryStream();
        var settings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(false),
            Indent = false,
            OmitXmlDeclaration = false,
        };
        using (var writer = XmlWriter.Create(buffer, settings))
        {
            writer.WriteStartDocument(standalone: true);
            document.Root!.WriteTo(writer);
            writer.WriteEndDocument();
        }

        return buffer.ToArray();
    }
}
