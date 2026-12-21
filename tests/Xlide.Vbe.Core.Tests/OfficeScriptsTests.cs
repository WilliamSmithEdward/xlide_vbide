using System.Text.Json;
using Xlide.Vbe.Core.Scripts;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class OfficeScriptsTests
{
    private const string ExcelMade =
        "{\"version\":\"0.3.0\",\"body\":\"function main(workbook: ExcelScript.Workbook) {\\n  let s = workbook.getActiveWorksheet();\\n}\","
        + "\"description\":\"Formats the sheet\",\"noCodeMetadata\":\"\",\"parameterInfo\":\"{\\\"version\\\":1}\",\"apiInfo\":\"{\\\"variant\\\":\\\"synchronous\\\"}\"}";

    [Fact]
    public void ReadsTheBodyAndDescription()
    {
        var text = OfficeScripts.TryRead(ExcelMade);
        Assert.NotNull(text);
        Assert.Equal("function main(workbook: ExcelScript.Workbook) {\n  let s = workbook.getActiveWorksheet();\n}", text.Body);
        Assert.Equal("Formats the sheet", text.Description);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("not json")]
    [InlineData("[1,2]")]
    [InlineData("{\"version\":\"0.3.0\"}")]
    [InlineData("{\"body\":42}")]
    public void RefusesWhatIsNotAScript(string? json)
    {
        Assert.Null(OfficeScripts.TryRead(json));
        if (json is not null)
        {
            Assert.Null(OfficeScripts.WithBody(json, "x"));
        }
    }

    [Fact]
    public void WritingTheBodyKeepsEveryOtherPropertyInItsPlace()
    {
        const string code = "function main(workbook: ExcelScript.Workbook) {\r\n  console.log(\"<a & b>\");\r\n}";
        var written = OfficeScripts.WithBody(ExcelMade, code);
        Assert.NotNull(written);

        using var before = JsonDocument.Parse(ExcelMade);
        using var after = JsonDocument.Parse(written);
        var names = after.RootElement.EnumerateObject().Select(p => p.Name).ToArray();
        Assert.Equal(before.RootElement.EnumerateObject().Select(p => p.Name).ToArray(), names);
        foreach (var property in before.RootElement.EnumerateObject().Where(p => p.Name != "body"))
        {
            Assert.Equal(property.Value.GetRawText(), after.RootElement.GetProperty(property.Name).GetRawText());
        }

        Assert.Equal(OfficeScripts.Normalize(code), after.RootElement.GetProperty("body").GetString());
        // Readable on disk: code characters are not escaped into \u sequences.
        Assert.Contains("<a & b>", written);
    }

    [Fact]
    public void ANewFileIsAScriptWithExcelsProperties()
    {
        var file = OfficeScripts.NewFile(OfficeScripts.StarterBody);
        var text = OfficeScripts.TryRead(file);
        Assert.NotNull(text);
        Assert.Equal(OfficeScripts.StarterBody, text.Body);
        using var document = JsonDocument.Parse(file);
        foreach (var name in new[] { "version", "body", "description", "noCodeMetadata", "parameterInfo", "apiInfo" })
        {
            Assert.True(document.RootElement.TryGetProperty(name, out _), name);
        }

        // The two nested properties are JSON inside a string, as Excel writes them.
        JsonDocument.Parse(document.RootElement.GetProperty("parameterInfo").GetString()!).Dispose();
        JsonDocument.Parse(document.RootElement.GetProperty("apiInfo").GetString()!).Dispose();
    }

    [Theory]
    [InlineData("Format Sheet", "Format Sheet.osts")]
    [InlineData("  Tidy  ", "Tidy.osts")]
    [InlineData("Report.osts", "Report.osts")]
    [InlineData("v1.2 cleanup", "v1.2 cleanup.osts")]
    public void NamesBecomeFileNames(string name, string expected)
    {
        Assert.Equal(expected, OfficeScripts.FileNameFor(name, out var refusal));
        Assert.Null(refusal);
    }

    [Theory]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData(".osts")]
    [InlineData("a/b")]
    [InlineData("a:b")]
    [InlineData("what?")]
    [InlineData("ends.")]
    [InlineData("~$lock")]
    [InlineData("CON")]
    [InlineData("com1")]
    [InlineData("LPT9.report")]
    public void BadNamesAreRefusedWithAReason(string name)
    {
        Assert.Null(OfficeScripts.FileNameFor(name, out var refusal));
        Assert.False(string.IsNullOrWhiteSpace(refusal));
    }

    [Fact]
    public void TooLongANameIsRefused()
    {
        Assert.NotNull(OfficeScripts.FileNameFor(new string('a', OfficeScripts.MaxNameLength), out _));
        Assert.Null(OfficeScripts.FileNameFor(new string('a', OfficeScripts.MaxNameLength + 1), out var refusal));
        Assert.Contains("128", refusal);
    }

    [Fact]
    public void FoldersAreUnderDocumentsOnceEach()
    {
        var folders = OfficeScripts.FoldersUnder([@"C:\Users\A\OneDrive", null, " ", @"C:\Users\A\OneDrive\", @"C:\Users\A\OneDrive - Contoso"]);
        Assert.Equal([@"C:\Users\A\OneDrive\Documents\Office Scripts", @"C:\Users\A\OneDrive - Contoso\Documents\Office Scripts"], folders);
        Assert.Equal("OneDrive - Contoso", OfficeScripts.LabelOf(folders[1]));
        Assert.Equal("Format Sheet", OfficeScripts.NameOf("Format Sheet.osts"));
    }

    [Fact]
    public void AStampChangesWithTheFile()
    {
        var when = new DateTime(2026, 12, 20, 9, 0, 0, DateTimeKind.Utc);
        Assert.Equal(OfficeScripts.Stamp(when, 10), OfficeScripts.Stamp(when, 10));
        Assert.NotEqual(OfficeScripts.Stamp(when, 10), OfficeScripts.Stamp(when, 11));
        Assert.NotEqual(OfficeScripts.Stamp(when, 10), OfficeScripts.Stamp(when.AddSeconds(1), 10));
    }
    [Fact]
    public void AddedFoldersFollowTheOneDrivesWithUniqueLabels()
    {
        var locations = OfficeScripts.Locations(
            [@"C:\Users\A\OneDrive"],
            [
                @"D:\others\Data\Excel\Office Scripts",
                @"D:\work\Scripts",
                @"E:\backup\Scripts\",
                @"C:\Users\A\OneDrive\Documents\Office Scripts",
                @"D:\work\Scripts",
                " ",
                @"F:\",
            ]);

        Assert.Equal(
            [
                (@"C:\Users\A\OneDrive\Documents\Office Scripts", "OneDrive", false),
                (@"D:\others\Data\Excel\Office Scripts", "Excel - Office Scripts", true),
                (@"D:\work\Scripts", "Scripts", true),
                (@"E:\backup\Scripts\", "Scripts (2)", true),
                (@"F:\", @"F:", true),
            ],
            locations.Select(one => (one.Path, one.Label, one.Added)));
        Assert.DoesNotContain(locations, one => one.Label.Contains('/', StringComparison.Ordinal));
    }

    [Fact]
    public void TheFolderSettingIsTrimmedAndKeptInOrder()
    {
        var settings = new Xlide.Vbe.Core.Editor.ProductSettings
        {
            OfficeScriptFolders = [@" D:\b\ ", "", @"D:\a", @"d:\B", @"E:\"],
        }.Normalized();

        Assert.Equal([@"D:\b", @"D:\a", @"E:\"], settings.OfficeScriptFolders);
        Assert.Null(new Xlide.Vbe.Core.Editor.ProductSettings { OfficeScriptFolders = [" "] }.Normalized().OfficeScriptFolders);

        // With none left the key goes from the file, rather than staying as null.
        Assert.DoesNotContain("officeScripts.folders", new Xlide.Vbe.Core.Editor.ProductSettings { OfficeScriptFolders = [] }.ToJson(), StringComparison.Ordinal);
    }
}
