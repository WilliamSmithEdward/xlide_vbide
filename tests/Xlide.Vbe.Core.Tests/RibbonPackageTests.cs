using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Xlide.Vbe.Core.Ribbon;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The custom UI parts inside an Office package. Office reads them only through the package's
/// relationships and content types, and a part it cannot find is silently no ribbon at all, so
/// these check the wiring in the file, not just the text.
/// </summary>
public class RibbonPackageTests
{
    private const string Ribbon2010 =
        """<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui"><ribbon><tabs><tab id="t" label="T"/></tabs></ribbon></customUI>""";

    private const string Ribbon2007 =
        """<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui"><ribbon/></customUI>""";

    private static readonly byte[] Png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 1, 2, 3];

    /// <summary>The smallest workbook-shaped package: content types, relationships and a workbook part.</summary>
    private static MemoryStream Workbook(bool declareXml = true)
    {
        var stream = new MemoryStream();
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            Add(zip, "[Content_Types].xml",
                """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"""
                + """<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"""
                + (declareXml ? """<Default Extension="xml" ContentType="application/xml"/>""" : string.Empty)
                + """<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>""");
            Add(zip, "_rels/.rels",
                """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"""
                + """<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""");
            Add(zip, "xl/workbook.xml", "<workbook/>");
        }

        stream.Position = 0;
        return stream;
    }

    private static void Add(ZipArchive zip, string path, string text)
    {
        using var entry = zip.CreateEntry(path).Open();
        entry.Write(Encoding.UTF8.GetBytes(text));
    }

    private static string Entry(Stream package, string path)
    {
        package.Position = 0;
        using var zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        var entry = zip.GetEntry(path);
        Assert.NotNull(entry);
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    private static bool HasEntry(Stream package, string path)
    {
        package.Position = 0;
        using var zip = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        return zip.GetEntry(path) is not null;
    }

    private static void Write(Stream package, RibbonChanges changes)
    {
        package.Position = 0;
        RibbonPackage.Write(package, changes);
        package.Position = 0;
    }

    private static RibbonChanges Texts(params (string Name, string Text)[] parts) =>
        RibbonChanges.None with { Texts = parts.ToDictionary(p => p.Name, p => p.Text) };

    [Fact]
    public void APackageWithoutCustomUIHasNoParts()
    {
        using var package = Workbook();

        Assert.Empty(RibbonPackage.Read(package));
    }

    [Fact]
    public void AddingThe2010PartWiresItWhereOfficeLooks()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010)));

        var rels = XDocument.Parse(Entry(package, "_rels/.rels"));
        var relationship = Assert.Single(rels.Root!.Elements(), r => r.Attribute("Type")!.Value == RibbonPackage.Relationship2010);
        Assert.Equal("customUI/customUI14.xml", relationship.Attribute("Target")!.Value);
        Assert.Equal(Ribbon2010, Entry(package, "customUI/customUI14.xml"));

        var part = Assert.Single(RibbonPackage.Read(package));
        Assert.Equal(RibbonPartKind.Office2010, part.Kind);
        Assert.Equal("customUI14.xml", part.Name);
        Assert.Equal(Ribbon2010, part.Text);
    }

    [Fact]
    public void BothPartsReadBackNewestFirst()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2007, Ribbon2007), (RibbonPackage.Name2010, Ribbon2010)));

        var parts = RibbonPackage.Read(package);

        Assert.Equal([RibbonPartKind.Office2010, RibbonPartKind.Office2007], parts.Select(p => p.Kind));
        Assert.Equal(RibbonPackage.Relationship2007,
            XDocument.Parse(Entry(package, "_rels/.rels")).Root!.Elements()
                .Single(r => r.Attribute("Target")!.Value == "customUI/customUI.xml").Attribute("Type")!.Value);
    }

    [Fact]
    public void RewritingAPartKeepsOneRelationship()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010)));
        var changed = Ribbon2010.Replace("label=\"T\"", "label=\"Mine\"", StringComparison.Ordinal);
        Write(package, Texts((RibbonPackage.Name2010, changed)));

        Assert.Single(XDocument.Parse(Entry(package, "_rels/.rels")).Root!.Elements(),
            r => r.Attribute("Type")!.Value == RibbonPackage.Relationship2010);
        Assert.Equal(changed, RibbonPackage.Read(package).Single().Text);
    }

    [Fact]
    public void AnXmlPartIsDeclaredWhenThePackageDeclaresNoXmlExtension()
    {
        using var package = Workbook(declareXml: false);
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010)));

        var types = Entry(package, "[Content_Types].xml");
        Assert.Contains("PartName=\"/customUI/customUI14.xml\"", types, StringComparison.Ordinal);
        Assert.Contains("ContentType=\"application/xml\"", types, StringComparison.Ordinal);
    }

    [Fact]
    public void APartIsFoundByItsRelationshipWhereverItIs()
    {
        using var package = Workbook();
        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry("_rels/.rels")!.Delete();
            Add(zip, "_rels/.rels",
                """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"""
                + """<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>"""
                + """<Relationship Id="R1" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="/ui/MyRibbon.xml"/></Relationships>""");
            Add(zip, "ui/MyRibbon.xml", Ribbon2010);
        }

        var part = Assert.Single(RibbonPackage.Read(package));
        Assert.Equal("ui/MyRibbon.xml", part.Path);

        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010.Replace("\"T\"", "\"U\"", StringComparison.Ordinal))));
        Assert.Contains("\"U\"", Entry(package, "ui/MyRibbon.xml"), StringComparison.Ordinal);
        Assert.False(HasEntry(package, "customUI/customUI14.xml"));
    }

    [Fact]
    public void APictureIsRelatedToItsPartAndDeclared()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010)) with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "logo", "png", Png)],
        });

        var rels = Entry(package, "customUI/_rels/customUI14.xml.rels");
        Assert.Contains("Id=\"logo\"", rels, StringComparison.Ordinal);
        Assert.Contains("Target=\"images/logo.png\"", rels, StringComparison.Ordinal);
        Assert.Contains("Extension=\"png\"", Entry(package, "[Content_Types].xml"), StringComparison.Ordinal);

        var image = Assert.Single(RibbonPackage.Read(package).Single().Images);
        Assert.Equal("logo", image.Id);
        Assert.Equal("customUI/images/logo.png", image.Path);
        Assert.Equal(Png, image.Bytes);
    }

    [Fact]
    public void APictureCanBeRenamedAndRemoved()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010)) with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "logo", "png", Png)],
        });

        Write(package, RibbonChanges.None with { RenameImages = [new RibbonImageRef(RibbonPackage.Name2010, "logo", "brand")] });
        Assert.Equal("brand", RibbonPackage.Read(package).Single().Images.Single().Id);

        Write(package, RibbonChanges.None with { RemoveImages = [new RibbonImageRef(RibbonPackage.Name2010, "brand")] });
        Assert.Empty(RibbonPackage.Read(package).Single().Images);
        Assert.False(HasEntry(package, "customUI/images/logo.png"));
        Assert.False(HasEntry(package, "customUI/_rels/customUI14.xml.rels"));
    }

    [Fact]
    public void APictureNameTakenOrInvalidIsRefused()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010)) with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "logo", "png", Png)],
        });

        Assert.Throws<RibbonPackageException>(() => Write(package, RibbonChanges.None with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "logo", "png", Png)],
        }));
        Assert.Throws<RibbonPackageException>(() => Write(package, RibbonChanges.None with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "2logo", "png", Png)],
        }));
        Assert.Throws<RibbonPackageException>(() => Write(package, RibbonChanges.None with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "doc", "pdf", Png)],
        }));
    }

    [Fact]
    public void APictureNeedsItsPart()
    {
        using var package = Workbook();

        var refusal = Assert.Throws<RibbonPackageException>(() => Write(package, RibbonChanges.None with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "logo", "png", Png)],
        }));
        Assert.Contains("Add the part first", refusal.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RemovingAPartTakesItsPicturesAndRelationshipWithIt()
    {
        using var package = Workbook();
        Write(package, Texts((RibbonPackage.Name2010, Ribbon2010), (RibbonPackage.Name2007, Ribbon2007)) with
        {
            AddImages = [new RibbonImageAdd(RibbonPackage.Name2010, "logo", "png", Png)],
        });

        Write(package, RibbonChanges.None with { RemoveParts = [RibbonPackage.Name2010] });

        Assert.Equal(RibbonPartKind.Office2007, Assert.Single(RibbonPackage.Read(package)).Kind);
        Assert.False(HasEntry(package, "customUI/customUI14.xml"));
        Assert.False(HasEntry(package, "customUI/_rels/customUI14.xml.rels"));
        Assert.False(HasEntry(package, "customUI/images/logo.png"));
        Assert.DoesNotContain(RibbonPackage.Relationship2010, Entry(package, "_rels/.rels"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"><ribbon>", "not well-formed")]
    [InlineData("<ribbon xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"/>", "must start with a <customUI>")]
    [InlineData("<customUI xmlns=\"urn:other\"/>", "namespace")]
    public void TextOfficeCannotReadIsRefusedBeforeAnythingIsWritten(string text, string why)
    {
        using var package = Workbook();
        var before = package.ToArray();

        var refusal = Assert.Throws<RibbonPackageException>(() => Write(package, Texts((RibbonPackage.Name2010, text))));

        Assert.Contains(why, refusal.Message, StringComparison.Ordinal);
        Assert.Equal(before, package.ToArray());
    }

    [Fact]
    public void ADocumentTypeIsRefusedNotFetched()
    {
        Assert.NotNull(RibbonPackage.CheckText(RibbonPackage.Name2010,
            "<!DOCTYPE customUI [<!ENTITY x SYSTEM \"file:///c:/windows/win.ini\">]><customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">&x;</customUI>"));
    }

    [Fact]
    public void WritingAFileGoesThroughACopyAndLeavesNothingBeside()
    {
        var folder = Directory.CreateTempSubdirectory("xlide-ribbon-");
        try
        {
            var path = Path.Combine(folder.FullName, "Book.xlsm");
            using (var package = Workbook())
            {
                File.WriteAllBytes(path, package.ToArray());
            }

            RibbonPackage.Write(path, Texts((RibbonPackage.Name2010, Ribbon2010)));

            Assert.Equal(Ribbon2010, RibbonPackage.Read(path).Single().Text);
            Assert.Equal(["Book.xlsm"], folder.GetFiles().Select(f => f.Name));
        }
        finally
        {
            folder.Delete(recursive: true);
        }
    }

    [Theory]
    [InlineData("Book.xlsm", true)]
    [InlineData("Tools.xlam", true)]
    [InlineData("Report.docm", true)]
    [InlineData("Deck.PPTM", true)]
    [InlineData("Old.xls", false)]
    [InlineData("Notes.txt", false)]
    public void OnlyOpenXmlPackagesCanHoldCustomUI(string file, bool can) =>
        Assert.Equal(can, RibbonPackage.CanHoldCustomUI(file));
}
