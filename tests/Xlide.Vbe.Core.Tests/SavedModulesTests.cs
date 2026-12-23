using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The attribute header of every module, read out of the saved document.
///
/// This is the only way the product can learn `VB_PredeclaredId`, which decides whether a class
/// module's own name is a value or a type - and therefore whether `Ticket.ChangeTest` is correct
/// code or `Variable not defined` (xlide_vscode#47). A code pane never shows the attribute and
/// the object model has no property for it.
///
/// Two halves, like <see cref="SavedDesignTests"/>. The TOLERANCE half needs nothing and always
/// runs, because the promise made to the analyzer is that an unreadable document answers UNKNOWN
/// rather than throwing or guessing: a wrong `false` here is a red squiggle under working code,
/// on every use of every predeclared singleton in the project. The AGREEMENT half runs against
/// the generated fixture and pins what the reader was built against, which was measured first in
/// the harness (tools\harness\vba-storage.mjs) against the same file.
/// </summary>
public class SavedModulesTests
{
    /// <summary>The fixture, or null on a checkout that has not generated one.</summary>
    private static string? Fixture() => TestFixtures.TryFind("LanguageFixture.xlsm");

    /* ---- tolerance: never throws, never guesses -------------------------------------------- */

    [Fact]
    public void ADocumentThatIsNotThereSaysNothing()
    {
        Assert.Null(SavedModules.For(null));
        Assert.Null(SavedModules.For(string.Empty));
        Assert.Null(SavedModules.For("   "));
        Assert.Null(SavedModules.For(Path.Combine(Path.GetTempPath(), "no-such-workbook.xlsm")));
    }

    [Fact]
    public void AFileThatIsNotAPackageSaysNothing()
    {
        var text = Path.Combine(Path.GetTempPath(), $"xlide-not-a-workbook-{Guid.NewGuid():N}.xlsm");
        File.WriteAllText(text, "This is not a package, and saying so must not throw.");

        try
        {
            Assert.Null(OfficePackage.ProjectBytes(text));
            Assert.Null(SavedModules.For(text));
        }

        finally
        {
            File.Delete(text);
        }
    }

    [Fact]
    public void LegacyCompoundFileAndUppercaseZipEntryAreHandledCleanly()
    {
        var ole = Path.Combine(Path.GetTempPath(), $"xlide-legacy-{Guid.NewGuid():N}.xls");
        var zipPath = Path.Combine(Path.GetTempPath(), $"xlide-case-{Guid.NewGuid():N}.xlsm");

        try
        {
            // OLE Compound Binary File signature (D0 CF 11 E0) must return null without throwing.
            File.WriteAllBytes(ole, [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
            Assert.Null(OfficePackage.ProjectBytes(ole));

            using (var archive = System.IO.Compression.ZipFile.Open(
                zipPath,
                System.IO.Compression.ZipArchiveMode.Create
            ))
            {
                var entry = archive.CreateEntry("XL/VBAPROJECT.BIN");
                using var stream = entry.Open();
                stream.Write([1, 2, 3, 4]);
            }

            Assert.Equal([1, 2, 3, 4], OfficePackage.ProjectBytes(zipPath));
        }

        finally
        {
            if (File.Exists(ole)) File.Delete(ole);

            if (File.Exists(zipPath)) File.Delete(zipPath);
        }
    }

    [Fact]
    public void BytesThatAreNotAContainerDecompressToNothing()
    {
        Assert.Null(VbaCompression.Decompress([], 0, 4096));
        Assert.Null(VbaCompression.Decompress([0x00, 0x01, 0x02], 0, 4096));
        Assert.Null(VbaCompression.Decompress([0x01], 5, 4096));

        // A caller asking for nothing gets nothing rather than an empty walk.
        Assert.Null(VbaCompression.Decompress([0x01, 0x00, 0xB0], 0, 0));
    }

    /* ---- agreement: the fixture's own modules ---------------------------------------------- */

    [Fact]
    public void APlainClassModuleIsNotPredeclared()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);

        // Gadget is a class module the fixture builder adds through the object model, so it is
        // born with the attribute set to False - and False is the ONLY state that reports.
        Assert.False(saved!.PredeclaredIdOf("Gadget"));
        Assert.True(saved.Knows("Gadget"));
    }

    [Fact]
    public void ExposureIsReadFromTheSameHeader()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);

        // A class added through the object model is Private, which a project referencing this
        // one cannot name (#207); a document module is always exposed. Both answers, so the
        // reader is shown reading the attribute and not a default.
        Assert.False(saved!.ExposedOf("Gadget"));
        Assert.True(saved.ExposedOf("ThisWorkbook"));

        // And a module the file never held is unknown, not hidden.
        Assert.Null(saved.ExposedOf("NoSuchModule"));
    }

    [Fact]
    public void TheProjectCodePageIsRead()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        // PROJECTCODEPAGE is the page the module streams are in. The fixture was saved by the
        // editor on this machine, so it names a real Windows page, and whatever page that is the
        // encoding for it must exist here to decode the streams with.
        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);
        Assert.InRange(saved!.CodePage, 1, ushort.MaxValue);
        Assert.Equal(saved.CodePage, AnsiText.For(saved.CodePage).CodePage);
    }

    [Fact]
    public void ADocumentModuleIsPredeclared()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);

        // Sheet and workbook modules always carry it, which is what makes their bare names usable
        // as values. The analyzer knows that from the module KIND, so this is not what the flag is
        // read for - but it is proof the reader is reading the real attribute and not a default.
        Assert.True(saved!.PredeclaredIdOf("ThisWorkbook"));
        Assert.True(saved.PredeclaredIdOf("Sheet1"));

        // A form has one too.
        Assert.True(saved.PredeclaredIdOf("EntryForm"));
    }

    [Fact]
    public void AStandardModuleCarriesNoSuchAttributeAndSaysUnknown()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);

        // A .bas header is one line, `Attribute VB_Name`. The module is KNOWN and the flag is not
        // there, and those are two different facts: unknown, not false.
        Assert.True(saved!.Knows("Shapes"));
        Assert.Null(saved.PredeclaredIdOf("Shapes"));
    }

    [Fact]
    public void AModuleTheSavedFileDoesNotCarryIsUnknown()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);

        // Which is every module added since the last save. Silence is the only safe answer.
        Assert.False(saved!.Knows("AddedSinceTheLastSave"));
        Assert.Null(saved.PredeclaredIdOf("AddedSinceTheLastSave"));
    }

    [Fact]
    public void AModuleTheImportReplacedStopsBeingAnswered()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        // A COPY, so the doubt raised here is keyed to a path no other test reads. Doubt lives
        // until the document is saved again, which is exactly the point of it.
        var copy = Path.Combine(Path.GetTempPath(), $"xlide-doubt-{Guid.NewGuid():N}.xlsm");
        File.Copy(fixture!, copy);

        try
        {
            var saved = SavedModules.For(copy);
            Assert.NotNull(saved);
            Assert.False(saved!.PredeclaredIdOf("Gadget"));

            // The import removes a class and puts another of the same name in its place. The file
            // still describes the OLD one, and the flag is the one thing about a class that the
            // editor will not let a developer change - so the file's answer is now about a module
            // that is gone, and answering it would be the one way this can be actively wrong.
            SavedModules.Doubt(copy, "Gadget");

            Assert.Null(saved.PredeclaredIdOf("Gadget"));
            Assert.False(saved.Knows("Gadget"));

            // And only that module. Doubt is per name, not a blanket over the document.
            Assert.True(saved.PredeclaredIdOf("ThisWorkbook"));
        }

        finally
        {
            File.Delete(copy);
        }
    }

    [Fact]
    public void SavingTheDocumentSettlesTheDoubt()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var copy = Path.Combine(Path.GetTempPath(), $"xlide-settle-{Guid.NewGuid():N}.xlsm");
        File.Copy(fixture!, copy);

        try
        {
            Assert.False(
                SavedModules
                    .For(copy)!
                    .PredeclaredIdOf("Gadget")
            );
            SavedModules.Doubt(copy, "Gadget");
            Assert.Null(
                SavedModules
                    .For(copy)!
                    .PredeclaredIdOf("Gadget")
            );

            // A SAVE is what makes the file describe the project again, and the file's own write
            // time is how that is noticed - nothing has to be told. Without this the doubt would
            // be permanent for the session, and a class would go unanswered for ever after one
            // import.
            File.SetLastWriteTimeUtc(
                copy,
                File
                    .GetLastWriteTimeUtc(copy)
                    .AddSeconds(5)
            );

            Assert.False(
                SavedModules
                    .For(copy)!
                    .PredeclaredIdOf("Gadget")
            );
        }

        finally
        {
            File.Delete(copy);
        }
    }

    [Fact]
    public void NamesAreMatchedTheWayTheLanguageMatchesThem()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var saved = SavedModules.For(fixture);
        Assert.NotNull(saved);

        // VBA resolves names case-insensitively, and the host reports whatever spelling the
        // editor holds. A lookup that missed on case would answer unknown for a module it has.
        Assert.False(saved!.PredeclaredIdOf("gadget"));
        Assert.False(saved.PredeclaredIdOf("GADGET"));
    }

    [Fact]
    public void ColdCacheAssertAndDoubtSurviveInitialForAndSettleOnSave()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var copy = Path.Combine(Path.GetTempPath(), $"xlide-cold-{Guid.NewGuid():N}.xlsm");
        File.Copy(fixture!, copy);

        try
        {
            // Assert and Doubt BEFORE the first SavedModules.For(copy) populates Cache.
            SavedModules.Assert(
                copy,
                "Gadget",
                new AttributeSet(
                    Name: "Gadget",
                    Description: null,
                    PredeclaredId: true,
                    Exposed: false,
                    Members: new Dictionary<string, MemberAttributes>(StringComparer.OrdinalIgnoreCase),
                    VariableDescriptions: new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                )
            );
            SavedModules.Doubt(copy, "ThisWorkbook");

            var saved = SavedModules.For(copy);
            Assert.NotNull(saved);
            Assert.True(saved!.PredeclaredIdOf("Gadget"));
            Assert.Null(saved.PredeclaredIdOf("ThisWorkbook"));

            // Advancing the file's write time settles both once re-read.
            File.SetLastWriteTimeUtc(
                copy,
                File
                    .GetLastWriteTimeUtc(copy)
                    .AddSeconds(5)
            );
            var afterSave = SavedModules.For(copy);
            Assert.NotNull(afterSave);
            Assert.False(afterSave!.PredeclaredIdOf("Gadget"));
            Assert.True(afterSave.PredeclaredIdOf("ThisWorkbook"));
        }

        finally
        {
            File.Delete(copy);
        }
    }

    [Fact]
    public void DoubtClearsPriorAssertedAttributesForSameModule()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No LanguageFixture.xlsm; run tools\\New-Fixture.ps1.");

        var copy = Path.Combine(Path.GetTempPath(), $"xlide-doubt-assert-{Guid.NewGuid():N}.xlsm");
        File.Copy(fixture!, copy);

        try
        {
            var saved = SavedModules.For(copy);
            Assert.NotNull(saved);

            SavedModules.Assert(
                copy,
                "Gadget",
                new AttributeSet(
                    Name: "Gadget",
                    Description: "Asserted",
                    PredeclaredId: true,
                    Exposed: true,
                    Members: new Dictionary<string, MemberAttributes>(StringComparer.OrdinalIgnoreCase),
                    VariableDescriptions: new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
                )
            );
            Assert.True(saved!.PredeclaredIdOf("Gadget"));

            SavedModules.Doubt(copy, "Gadget");
            Assert.Null(saved.PredeclaredIdOf("Gadget"));
            Assert.Null(saved.ExposedOf("Gadget"));
            Assert.Null(saved.AttributesOf("Gadget"));
            Assert.False(saved.Knows("Gadget"));
            Assert.Null(SavedModules.AssertedFor(copy, "Gadget"));
        }

        finally
        {
            File.Delete(copy);
        }
    }

    [Fact]
    public void NumericBooleanFlagsParseConsistentlyAcrossSavedModulesAndModuleAttributes()
    {
        Assert.True(ModuleAttributes.BooleanValue("-1"));
        Assert.True(ModuleAttributes.BooleanValue(" True "));
        Assert.False(ModuleAttributes.BooleanValue("0"));
        Assert.False(ModuleAttributes.BooleanValue(" false "));
        Assert.Null(ModuleAttributes.BooleanValue("2"));

        var cfbBytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "Version4Storage.cfb"));
        var dirAt = cfbBytes
            .AsSpan()
            .IndexOf(FixturePattern(3, 1024));
        var modAt = cfbBytes
            .AsSpan()
            .IndexOf(FixturePattern(4, 64));
        Assert.True(dirAt >= 0 && modAt >= 0);

        var rawDir = BuildSingleModuleDir("Module1");
        WriteRawOvbaContainer(cfbBytes.AsSpan(dirAt, 512), rawDir);

        var rawMod = Encoding.ASCII.GetBytes(
            "Attribute VB_Name = \"Module1\"\r\n"
                + "Attribute VB_PredeclaredId = -1\r\n"
                + "Attribute VB_Exposed = 0\r\n"
                + "Option Explicit\r\n"
        );
        WriteRawOvbaContainer(cfbBytes.AsSpan(modAt, 300), rawMod);

        var zipPath = Path.Combine(Path.GetTempPath(), $"xlide-numflags-{Guid.NewGuid():N}.xlsm");

        try
        {
            using (var archive = ZipFile.Open(zipPath, ZipArchiveMode.Create))
            {
                var entry = archive.CreateEntry("xl/vbaProject.bin");
                using var stream = entry.Open();
                stream.Write(cfbBytes);
            }

            var saved = SavedModules.For(zipPath);
            Assert.NotNull(saved);
            Assert.True(saved!.PredeclaredIdOf("Module1"));
            Assert.False(saved.ExposedOf("Module1"));

            var full = saved.AttributesOf("Module1");
            Assert.NotNull(full);
            Assert.Equal(saved.PredeclaredIdOf("Module1"), full!.PredeclaredId);
            Assert.Equal(saved.ExposedOf("Module1"), full.Exposed);
        }

        finally
        {
            if (File.Exists(zipPath))
            {
                File.Delete(zipPath);
            }
        }
    }

    private static byte[] FixturePattern(int seed, int length)
    {
        var bytes = new byte[length];

        for (var i = 0; i < length; i++)
        {
            bytes[i] = (byte)((seed * 31) + (i * 7) + (i >> 9));
        }

        return bytes;
    }

    private static byte[] BuildSingleModuleDir(string moduleName)
    {
        var nameBytes = Encoding.ASCII.GetBytes(moduleName);
        using var ms = new MemoryStream();
        using var w = new BinaryWriter(ms);

        w.Write((ushort)0x0003); // PROJECTCODEPAGE
        w.Write(2u);
        w.Write((ushort)1252);

        w.Write((ushort)0x000F); // PROJECTMODULES
        w.Write(2u);
        w.Write((ushort)1);

        w.Write((ushort)0x0013); // PROJECTCOOKIE
        w.Write(2u);
        w.Write((ushort)0xFFFF);

        w.Write((ushort)0x0019); // MODULENAME
        w.Write((uint)nameBytes.Length);
        w.Write(nameBytes);

        w.Write((ushort)0x001A); // MODULESTREAMNAME
        w.Write((uint)nameBytes.Length);
        w.Write(nameBytes);

        w.Write((ushort)0x0031); // MODULEOFFSET
        w.Write(4u);
        w.Write(0u);

        w.Write((ushort)0x002B); // MODULEEND
        w.Write(0u);

        return ms.ToArray();
    }

    private static void WriteRawOvbaContainer(Span<byte> target, ReadOnlySpan<byte> payload)
    {
        target.Clear();
        target[0] = 0x01;
        BinaryPrimitives.WriteUInt16LittleEndian(target[1..], (ushort)(0x3000 | (payload.Length - 1)));
        payload.CopyTo(target[3..]);
    }
}
