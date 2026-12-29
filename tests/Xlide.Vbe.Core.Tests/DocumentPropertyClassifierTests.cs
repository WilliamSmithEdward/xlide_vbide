using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class DocumentPropertyClassifierTests
{
    [Fact]
    public void ClassifiesWorksheetByStandardWidth()
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Name", "StandardWidth", "Visible" };

        var (kind, allowed) = DocumentPropertyClassifier.Classify(names);

        Assert.Equal("Worksheet", kind);
        Assert.Same(DocumentPropertyClassifier.WorksheetProperties, allowed);
        Assert.Contains("StandardWidth", allowed);
        Assert.Contains("Visible", allowed);
    }

    [Fact]
    public void ClassifiesWorkbookByDate1904()
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Name", "Date1904", "Saved" };

        var (kind, allowed) = DocumentPropertyClassifier.Classify(names);

        Assert.Equal("Workbook", kind);
        Assert.Same(DocumentPropertyClassifier.WorkbookProperties, allowed);
        Assert.Contains("Date1904", allowed);
        Assert.Contains("IsAddin", allowed);
    }

    [Fact]
    public void ClassifiesChartSheetByChartTypeWithAllBrowsableProperties()
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "AutoScaling", "BarShape", "ChartType", "HasLegend", "Name", "PlotBy", "Visible"
        };

        var (kind, allowed) = DocumentPropertyClassifier.Classify(names);

        Assert.Equal("Chart", kind);
        Assert.Same(DocumentPropertyClassifier.ChartProperties, allowed);
        Assert.Equal(29, allowed.Count);
        Assert.Contains("AutoScaling", allowed);
        Assert.Contains("BarShape", allowed);
        Assert.Contains("ChartColor", allowed);
        Assert.Contains("ChartStyle", allowed);
        Assert.Contains("ChartType", allowed);
        Assert.Contains("DisplayBlanksAs", allowed);
        Assert.Contains("HasLegend", allowed);
        Assert.Contains("Name", allowed);
        Assert.Contains("PlotBy", allowed);
        Assert.Contains("Visible", allowed);
    }

    [Fact]
    public void ClassifiesChartSheetCaseInsensitivelyAndByHasLegendMarker()
    {
        var names = new HashSet<string>(StringComparer.Ordinal) { "name", "haslegend" };

        var (kind, allowed) = DocumentPropertyClassifier.Classify(names);

        Assert.Equal("Chart", kind);
        Assert.Same(DocumentPropertyClassifier.ChartProperties, allowed);
    }

    [Fact]
    public void FallsBackToDocumentWithNameOnlyForUnrecognizedHostDocuments()
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Name", "CustomProp" };

        var (kind, allowed) = DocumentPropertyClassifier.Classify(names);

        Assert.Equal("Document", kind);
        Assert.Equal(["Name"], allowed);
    }

    [Fact]
    public void AllowListsContainNoDuplicatePropertyNames()
    {
        foreach (var list in new[]
        {
            DocumentPropertyClassifier.WorksheetProperties, DocumentPropertyClassifier.WorkbookProperties,
            DocumentPropertyClassifier.ChartProperties
        })
        {
            var distinct = new HashSet<string>(list, StringComparer.OrdinalIgnoreCase);
            Assert.Equal(list.Count, distinct.Count);
        }
    }
}
