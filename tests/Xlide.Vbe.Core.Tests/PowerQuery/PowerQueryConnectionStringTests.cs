using Xlide.Vbe.Core.PowerQuery;
using Xunit;

namespace Xlide.Vbe.Core.Tests.PowerQuery;

public sealed class PowerQueryConnectionStringTests
{
    [Theory]
    [InlineData("OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Sales", true)]
    [InlineData("Provider=\"Microsoft.Mashup.OleDb.1\";Location='Q1;Sales'", true)]
    [InlineData("OLEDB;Provider=SQLOLEDB;Data Source=localhost", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void IsMashupProviderDetectsMashupConnections(string? conn, bool expected) =>
        Assert.Equal(expected, PowerQueryConnectionString.IsMashupProvider(conn));

    [Theory]
    [InlineData("Sales", "Sales")]
    [InlineData("Sales Q1", "Sales Q1")]
    [InlineData("Sales;Q1", "\"Sales;Q1\"")]
    [InlineData("Sales \"Q1\" = 1", "\"Sales \"\"Q1\"\" = 1\"")]
    [InlineData(" Leading", "\" Leading\"")]
    [InlineData("O'Brien", "\"O'Brien\"")]
    public void FormatAndExtractRoundTripQueryNames(string queryName, string expectedFormatted)
    {
        Assert.Equal(expectedFormatted, PowerQueryConnectionString.FormatPropertyValue(queryName));

        var conn = PowerQueryConnectionString.BuildMashupConnectionString(queryName);
        Assert.True(PowerQueryConnectionString.IsMashupProvider(conn));
        Assert.Equal(queryName, PowerQueryConnectionString.ExtractProperty(conn, "Location"));
    }

    [Fact]
    public void ExtractPropertyHandlesSingleQuotedAndDoubledEscapes()
    {
        const string singleQuoted =
            "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location='Sales; ''2026''';Extended Properties=\"\"";
        Assert.Equal("Sales; '2026'", PowerQueryConnectionString.ExtractProperty(singleQuoted, "Location"));

        const string doubleQuoted =
            "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Location = \"Q1; \"\"North\"\"\" ; Data Source=$Workbook$";
        Assert.Equal("Q1; \"North\"", PowerQueryConnectionString.ExtractProperty(doubleQuoted, "Location"));
    }

    [Fact]
    public void RewriteLocationPreservesOtherPropertiesWithEmbeddedSemicolons()
    {
        const string original =
            "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=\"Old;Name\";Extended Properties=\"A=1;B=2\"";
        var updated = PowerQueryConnectionString.RewriteLocation(original, "New; \"Name\"");

        Assert.Equal("New; \"Name\"", PowerQueryConnectionString.ExtractProperty(updated, "Location"));
        Assert.Equal("$Workbook$", PowerQueryConnectionString.ExtractProperty(updated, "Data Source"));
        Assert.Equal("A=1;B=2", PowerQueryConnectionString.ExtractProperty(updated, "Extended Properties"));
    }

    [Fact]
    public void BuildSelectCommandTextEscapesClosingBrackets()
    {
        Assert.Equal("SELECT * FROM [Sales]", PowerQueryConnectionString.BuildSelectCommandText("Sales"));
        Assert.Equal(
            "SELECT * FROM [Sales [2026]]]",
            PowerQueryConnectionString.BuildSelectCommandText("Sales [2026]")
        );
    }
}
