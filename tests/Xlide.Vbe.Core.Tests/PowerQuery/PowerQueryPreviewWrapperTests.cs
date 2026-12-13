using Xlide.Vbe.Core.PowerQuery;
using Xunit;

namespace Xlide.Vbe.Core.Tests.PowerQuery;

public sealed class PowerQueryPreviewWrapperTests
{
    [Theory]
    [InlineData("Source", "Source")]
    [InlineData("Step.One", "Step.One")]
    [InlineData("Filtered Rows", "#\"Filtered Rows\"")]
    [InlineData("let", "#\"let\"")]
    [InlineData("A.in", "#\"A.in\"")]
    [InlineData("A \"B\"", "#\"A \"\"B\"\"\"")]
    public void FormatMIdentifierQuotesReservedAndSpecialNames(string raw, string expected)
    {
        Assert.Equal(expected, PowerQueryPreviewWrapper.FormatMIdentifier(raw));
    }

    [Fact]
    public void TryRewriteForStepTargetsIntermediateStepAndIgnoresNestedLetAndComments()
    {
        const string formula = """
            // let Fake = 1 in Fake
            let
                Source = #table({"Id"}, {{1}, {2}}),
                #"Filtered Rows" = let Inner = 10 in Table.FirstN(Source, Inner),
                Step.Final = Table.AddColumn(#"Filtered Rows", "Text", each "in Source")
            in
                Step.Final
            """;

        Assert.True(PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Source", out var srcStep, out var err1));
        Assert.Null(err1);
        Assert.EndsWith("in\r\n    Source", srcStep);

        Assert.True(PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Filtered Rows", out var midStep, out var err2));
        Assert.Null(err2);
        Assert.EndsWith("in\r\n    #\"Filtered Rows\"", midStep);

        Assert.True(PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Step.Final", out var dotStep, out var err3));
        Assert.Null(err3);
        Assert.EndsWith("in\r\n    Step.Final", dotStep);

        // Nested binding 'Inner' is NOT a top-level step
        Assert.False(PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Inner", out _, out var err4));
        Assert.Contains("Inner", err4);
    }

    [Fact]
    public void TryRewriteForStepRejectsNonLetFormula()
    {
        Assert.False(PowerQueryPreviewWrapper.TryRewriteForStep("42", "Source", out _, out var err));
        Assert.Contains("let", err);
    }

    [Fact]
    public void TryBuildWrappedFormulaGeneratesChunkedJsonEnvelopeWithDrillPath()
    {
        const string formula = "let\r\n    Source = #table({\"A\", \"Nested\"}, {{1, [X = 10]}}),\r\n    Out = Source\r\nin\r\n    Out";
        var drill = new[]
        {
            new PreviewDrillStep("cell", Row: 0, Column: "Nested"),
            new PreviewDrillStep("field", Field: "X"),
        };

        var ok = PowerQueryPreviewWrapper.TryBuildWrappedFormula(
            formula,
            stepName: "Source",
            maxRows: 50,
            maxColumns: 20,
            drillPath: drill,
            out var wrapped,
            out var error);

        Assert.True(ok, error);
        Assert.Null(error);
        Assert.Contains("__xlide_maxRows = 50,", wrapped);
        Assert.Contains("__xlide_maxCols = 20,", wrapped);
        Assert.Contains("Table.Buffer(Table.FirstN(__v, __xlide_maxRows + 1))", wrapped);
        Assert.Contains("Table.Schema(__buffered)", wrapped);
        Assert.Contains("Splitter.SplitTextByRepeatedLengths(28000)", wrapped);
        Assert.Contains("Record.Field(Table.FirstN(__xlide_d0[Value], 0 + 1){0}, \"Nested\")", wrapped);
        Assert.Contains("Record.Field(__xlide_d1[Value], \"X\")", wrapped);
        Assert.Contains("in\r\n    Source", wrapped);
    }

    [Fact]
    public void TryBuildWrappedFormulaRejectsInvalidDrillHops()
    {
        Assert.False(PowerQueryPreviewWrapper.TryBuildWrappedFormula(
            "1",
            null,
            50,
            20,
            [new PreviewDrillStep("cell", Row: -1, Column: "A")],
            out _,
            out var err1));
        Assert.NotNull(err1);

        Assert.False(PowerQueryPreviewWrapper.TryBuildWrappedFormula(
            "1",
            null,
            50,
            20,
            [new PreviewDrillStep("bogus")],
            out _,
            out var err2));
        Assert.NotNull(err2);
    }
}
