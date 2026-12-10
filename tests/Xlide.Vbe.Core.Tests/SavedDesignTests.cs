using Xlide.Vbe.Core.Forms;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The saved baseline: which properties a workbook's own storage says are not the file format
/// default.
///
/// Two halves, deliberately. The TOLERANCE half needs nothing and always runs, because the
/// promise this makes to the projection is that it never throws and never lies - a workbook it
/// cannot read is a form with no baseline, which is a real answer. The AGREEMENT half runs
/// against the generated fixture and pins the numbers the reader was built against; the fixture
/// is machine-made rather than committed, so it skips where there is none, and the same
/// comparison is driven live from designer-features.mjs against the running editor.
/// </summary>
public class SavedDesignTests
{
    /// <summary>The fixture, or null on a checkout that has not generated one.</summary>
    private static string? Fixture()
    {
        var here = AppContext.BaseDirectory;
        for (var up = 0; up < 8 && here is not null; up++)
        {
            if (File.Exists(Path.Combine(here, "xlide_vbide.slnx")))
            {
                var fixture = Path.Combine(here, "artifacts", "fixtures", "FormFixture.xlsm");
                return File.Exists(fixture) ? fixture : null;
            }

            here = Path.GetDirectoryName(here);
        }

        return null;
    }

    [Fact]
    public void AWorkbookThatIsNotThereHasNoBaseline()
    {
        Assert.Null(SavedDesign.For(null));
        Assert.Null(SavedDesign.For(string.Empty));
        Assert.Null(SavedDesign.For("   "));
        Assert.Null(SavedDesign.For(Path.Combine(Path.GetTempPath(), "no-such-workbook.xlsm")));
    }

    [Fact]
    public void AFileThatIsNotAWorkbookHasNoBaseline()
    {
        var text = Path.Combine(Path.GetTempPath(), $"xlide-not-a-workbook-{Guid.NewGuid():N}.xlsm");
        File.WriteAllText(text, "This is not a package, and saying so must not throw.");
        try
        {
            Assert.Null(SavedDesign.For(text));
        }
        finally
        {
            File.Delete(text);
        }
    }

    [Fact]
    public void BytesThatAreNotACompoundFileAreRefusedRatherThanParsed()
    {
        Assert.Null(CompoundFile.TryRead([]));
        Assert.Null(CompoundFile.TryRead(new byte[511]));
        Assert.Null(CompoundFile.TryRead(new byte[4096]));

        // The right length and the wrong signature is the case that would otherwise walk a FAT
        // made of zeroes.
        var wrong = new byte[4096];
        wrong[0] = 0xD0;
        Assert.Null(CompoundFile.TryRead(wrong));
    }

    [Fact]
    public void TheFixtureReportsWhatItWasBuiltWith()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No FormFixture.xlsm; run tools\\New-FormFixture.ps1.");

        var design = SavedDesign.For(fixture);
        Assert.NotNull(design);
        Assert.True(design.Knows("EntryForm"));
        Assert.False(design.Knows("NoSuchForm"));

        // form-plan.mjs gives the OK button a caption and a picture with a placement, and the
        // Image nothing but a picture. Both come back as exactly that.
        Assert.Contains("Caption", design.ChangedOn("EntryForm", "OkButton"));
        Assert.Contains("Picture", design.ChangedOn("EntryForm", "OkButton"));
        Assert.Contains("PicturePosition", design.ChangedOn("EntryForm", "OkButton"));
        Assert.Contains("Picture", design.ChangedOn("EntryForm", "Badge"));
        Assert.Contains("PictureSizeMode", design.ChangedOn("EntryForm", "Badge"));
        Assert.DoesNotContain("Caption", design.ChangedOn("EntryForm", "Badge"));

        // A ScrollBar and a SpinButton differ from the file's default in one thing each.
        Assert.Contains("Orientation", design.ChangedOn("EntryForm", "Amount"));
        Assert.Contains("Orientation", design.ChangedOn("EntryForm", "Steps"));

        // Containment: one storage deep for the Frame, two for a control on a MultiPage's page.
        Assert.Contains("Caption", design.ChangedOn("EntryForm", "Options.PickGround"));
        Assert.Contains("Caption", design.ChangedOn("EntryForm", "Options.PickAir"));
        Assert.Contains("Caption", design.ChangedOn("EntryForm", "Wizard.Page1.Agree"));

        // A control nobody asked about, and a control that is not there.
        Assert.Empty(design.ChangedOn("EntryForm", "NoSuchControl"));
        Assert.Empty(design.ChangedOn("NoSuchForm", "OkButton"));
    }

    [Fact]
    public void NothingStructuralReachesTheAnswer()
    {
        var fixture = Fixture();
        Assert.SkipWhen(fixture is null, "No FormFixture.xlsm; run tools\\New-FormFixture.ps1.");

        var design = SavedDesign.For(fixture);
        Assert.NotNull(design);

        var controls = design.Controls("EntryForm").ToList();
        Assert.NotEmpty(controls);

        // A MultiPage carries its own TabStrip as a nameless site. Nothing can ask about a
        // control with no name, so it must not be in the answer under any spelling.
        Assert.DoesNotContain(controls, one => one.Contains('?', StringComparison.Ordinal));

        foreach (var control in controls)
        {
            var changed = design.ChangedOn("EntryForm", control);

            // Size is MUST-be-1 in every mask and TabIndex is set on all but the first control,
            // so either one appearing means the structural filter stopped working - and a list
            // that always says the same thing says nothing.
            Assert.DoesNotContain("Size", changed);
            Assert.DoesNotContain("TabIndex", changed);
            Assert.DoesNotContain("ObjectStreamSize", changed);
            Assert.DoesNotContain("ClsidCacheIndex", changed);

            // The list is sorted and free of repeats, because a control described twice - once as
            // a site, once by its own storage - merges rather than appending.
            Assert.Equal(changed.Distinct().Order(StringComparer.Ordinal), changed);
        }
    }

    [Fact]
    public void ReadSitesSkipsFormFontAndPictureStreamDataDeterministically()
    {
        // Construct a minimal MS-OFORMS FormControl stream containing BOTH a Font (TextProps with
        // small PropMask = 0x05 and FontEffects = 0, which previously false-matched the byte probe)
        // AND a Picture (StdPicture carrying a BMP header with biSize = 40, biWidth = 320), followed
        // by FormSiteData holding 1 site named "OkButton".
        using var ms = new MemoryStream();
        using var w = new BinaryWriter(ms);

        // Version(2) + cbForm(2) + FormPropMask(4) + BooleanProperties(4)
        // Bits set: bit 6 (BooleanProperties), bit 20 (Font), bit 21 (Picture).
        uint formMask = (1u << 6) | (1u << 20) | (1u << 21);
        w.Write((ushort)0x0400); // Version
        w.Write((ushort)8);      // cbForm = PropMask(4) + BooleanProperties(4)
        w.Write(formMask);
        w.Write(0x00008004u);    // Enabled | FORMFLAG_DONTSAVECLASSTABLE

        // FormStreamData[0]: Font (GUID_TextProps + TextProps)
        w.Write(new byte[] { 0x20, 0x09, 0xC2, 0xAF, 0x4E, 0xDA, 0xCE, 0x11, 0x9B, 0x94, 0x00, 0xAA, 0x00, 0x4B, 0x9C, 0x8A });
        w.Write((ushort)0x0200); // TextProps Version
        w.Write((ushort)8);      // cbTextProps
        w.Write(0x00000005u);    // PropMask = 5 (in 1..999)
        w.Write(0x00000000u);    // FontEffects = 0 (would trigger old probe!)

        // FormStreamData[1]: Picture (CLSID_StdPicture + StdPicture with BMP biSize=40, biWidth=320)
        w.Write(new byte[] { 0x04, 0x52, 0xE3, 0x0B, 0x91, 0x8F, 0xCE, 0x11, 0x9D, 0xE3, 0x00, 0xAA, 0x00, 0x4B, 0xB8, 0x51 });
        w.Write(0x0000746Cu);    // StdPicture preamble
        w.Write(16u);            // cbPic = 16
        w.Write(40u);            // biSize = 40 (in 1..999)
        w.Write(10u);            // small size (would trigger old probe!)
        w.Write(0UL);

        // FormSiteData: 1 site ("OkButton", ClsidCacheIndex = 17 CommandButton)
        // OleSiteConcreteControl: Version(2) + cbSite(2) + PropMask(4) + DataBlock + ExtraDataBlock
        // PropMask bits: bit 0 (Name=8 bytes Latin1), bit 2 (ID=1), bit 7 (ClsidCacheIndex=17)
        var siteBytes = new byte[4 + 24];
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(siteBytes.AsSpan(2), 24);
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(siteBytes.AsSpan(4), (1u << 0) | (1u << 2) | (1u << 7));
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(siteBytes.AsSpan(8), 0x80000008u); // Name: 8-byte Latin1
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(siteBytes.AsSpan(12), 1u);          // ID = 1
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16LittleEndian(siteBytes.AsSpan(16), 17);          // CommandButton
        System.Text.Encoding.Latin1.GetBytes("OkButton").CopyTo(siteBytes, 20);

        // SiteDepthsAndTypes: 2 bytes + 2 bytes ArrayPadding = 4 bytes
        var countOfBytes = (uint)(4 + siteBytes.Length);
        w.Write(1u);                    // CountOfSites
        w.Write(countOfBytes);          // CountOfBytes
        w.Write(new byte[] { 0x00, 0x01, 0x00, 0x00 }); // Depth=0, Type=1, 2-byte pad
        w.Write(siteBytes);

        var parsed = SavedDesign.ReadSites(ms.ToArray());
        Assert.NotNull(parsed);
        var site = Assert.Single(parsed.Value.Sites);
        Assert.Equal("OkButton", site.Name);
        Assert.Equal("CommandButton", site.Kind);
    }
}
