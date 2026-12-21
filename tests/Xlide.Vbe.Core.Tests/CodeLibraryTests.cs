using Xlide.Vbe.Core.Library;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>The code library against a real SQLite file (Windows' own winsqlite3), one per test.</summary>
public sealed class CodeLibraryTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "xlide-library-tests", Guid.NewGuid().ToString("N"));
    private DateTime _now = new(2026, 12, 20, 9, 0, 0, DateTimeKind.Utc);

    private CodeLibrary OpenLibrary() => CodeLibrary.Open(Path.Combine(_folder, CodeLibrary.FileName), () => _now);

    public void Dispose()
    {
        try
        {
            Directory.Delete(_folder, recursive: true);
        }
        catch (IOException)
        {
            // A WAL file still closing: the temp folder is the system's to clean.
        }
    }

    [Fact]
    public void SavesAndReadsBackEveryKind()
    {
        using var library = OpenLibrary();
        foreach (var kind in LibraryKinds.All)
        {
            library.Save(kind, "Tools", $"code for {kind}\r\nline 2", "what it does", "Book1.xlsm");
        }

        var items = library.List();
        Assert.Equal(LibraryKinds.All.Count, items.Count);
        Assert.All(items, item =>
        {
            Assert.Equal("Tools", item.Name);
            Assert.Equal($"code for {item.Kind}\nline 2", item.Content);
            Assert.Equal("what it does", item.Description);
            Assert.Equal("Book1.xlsm", item.Source);
            Assert.Equal(0, item.Versions);
        });
    }

    [Fact]
    public void TextThatIsNotAsciiComesBackTheSame()
    {
        using var library = OpenLibrary();
        const string code = "=LAMBDA(x, \"Grüße ✓ 漢字 😀\" & x)";
        var saved = library.Save(LibraryKinds.Name, "Greet", code);
        Assert.Equal(code, library.Get(saved.Id)!.Content);
    }

    [Fact]
    public void SavingOverAnItemKeepsTheOldTextAsAVersion()
    {
        using var library = OpenLibrary();
        var first = library.Save(LibraryKinds.Python, "Clean", "a = 1");
        _now = _now.AddMinutes(5);
        var second = library.Save(LibraryKinds.Python, "clean", "a = 2");

        Assert.Equal(first.Id, second.Id);
        Assert.Equal("Clean", second.Name);
        Assert.Equal("a = 2", second.Content);
        Assert.Equal(1, second.Versions);
        var version = Assert.Single(library.Versions(second.Id));
        Assert.Equal("a = 1", version.Content);
        Assert.Equal(first.Modified, version.Saved);

        // The same text again is no new version.
        Assert.Equal(1, library.Save(LibraryKinds.Python, "Clean", "a = 2").Versions);
    }

    [Fact]
    public void RestoringPutsTheOldTextBackAndKeepsTheCurrentOne()
    {
        using var library = OpenLibrary();
        var item = library.Save(LibraryKinds.Script, "Report", "v1");
        library.Update(item.Id, "v2");
        var v1 = library.Versions(item.Id).Single();

        var restored = library.Restore(item.Id, v1.Id);
        Assert.Equal("v1", restored!.Content);
        Assert.Equal(["v2", "v1"], library.Versions(item.Id).Select(v => v.Content));
    }

    [Fact]
    public void VersionsStopAtTheLimit()
    {
        using var library = OpenLibrary();
        var item = library.Save(LibraryKinds.Vba, "Module1", "0");
        for (var i = 1; i <= CodeLibrary.MaxVersionsPerItem + 5; i++)
        {
            library.Update(item.Id, i.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        var versions = library.Versions(item.Id);
        Assert.Equal(CodeLibrary.MaxVersionsPerItem, versions.Count);
        Assert.Equal((CodeLibrary.MaxVersionsPerItem + 4).ToString(System.Globalization.CultureInfo.InvariantCulture), versions[0].Content);
    }

    [Fact]
    public void KindsHaveTheirOwnNames()
    {
        using var library = OpenLibrary();
        var vba = library.Save(LibraryKinds.Vba, "Tools", "Sub A()\nEnd Sub");
        var name = library.Save(LibraryKinds.Name, "Tools", "=1");
        Assert.NotEqual(vba.Id, name.Id);
    }

    [Fact]
    public void RenameRefusesANameTheKindAlreadyHas()
    {
        using var library = OpenLibrary();
        var a = library.Save(LibraryKinds.Name, "Alpha", "=1");
        library.Save(LibraryKinds.Name, "Beta", "=2");
        Assert.Throws<ArgumentException>(() => library.Rename(a.Id, "beta"));
        Assert.Equal("ALPHA", library.Rename(a.Id, "ALPHA")!.Name);
        Assert.Equal("Gamma", library.Rename(a.Id, " Gamma ")!.Name);
    }

    [Fact]
    public void DeleteTakesTheVersionsWithIt()
    {
        using var library = OpenLibrary();
        var item = library.Save(LibraryKinds.PowerQuery, "Sales", "let a = 1 in a");
        library.Update(item.Id, "let a = 2 in a");
        Assert.True(library.Delete(item.Id));
        Assert.False(library.Delete(item.Id));
        Assert.Null(library.Get(item.Id));
        Assert.Empty(library.Versions(item.Id));
    }

    [Theory]
    [InlineData("vba", "")]
    [InlineData("vba", "   ")]
    [InlineData("vba", "a\nb")]
    [InlineData("macro", "Fine")]
    public void BadKindsAndNamesAreRefused(string kind, string name)
    {
        using var library = OpenLibrary();
        Assert.Throws<ArgumentException>(() => library.Save(kind, name, "x"));
    }

    [Fact]
    public void TheLibraryOutlivesItsProcessHandle()
    {
        long id;
        using (var library = OpenLibrary())
        {
            id = library.Save(LibraryKinds.Name, "Rate", "=0.2", "VAT").Id;
        }

        using var reopened = OpenLibrary();
        var item = reopened.Get(id);
        Assert.NotNull(item);
        Assert.Equal("=0.2", item.Content);
        Assert.Equal("VAT", item.Description);
    }

    [Fact]
    public void QuotesAndInjectionAreJustText()
    {
        using var library = OpenLibrary();
        const string name = "x'); DROP TABLE items; --";
        library.Save(LibraryKinds.Vba, name, "'comment\nSub A(): MsgBox \"it's\": End Sub");
        Assert.Equal(name, Assert.Single(library.List()).Name);
    }
}
