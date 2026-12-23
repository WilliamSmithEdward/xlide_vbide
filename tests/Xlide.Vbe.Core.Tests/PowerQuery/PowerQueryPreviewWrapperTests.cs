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
    [InlineData("A#(lf)B", "#\"A#(#)(lf)B\"")]
    [InlineData("Line1\r\nLine2\t!", "#\"Line1#(cr)#(lf)Line2#(tab)!\"")]
    public void FormatMIdentifierQuotesReservedAndSpecialNames(string raw, string expected) =>
        Assert.Equal(expected, PowerQueryPreviewWrapper.FormatMIdentifier(raw));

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

        Assert.True(
            PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Filtered Rows", out var midStep, out var err2)
        );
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
        const string formula =
            "let\r\n    Source = #table({\"A\", \"Nested\"}, {{1, [X = 10]}}),\r\n    Out = Source\r\nin\r\n    Out";
        var drill = new[]
        {
            new PreviewDrillStep("cell", Row: 0, Column: "Nested"),
            new PreviewDrillStep("field", Field: "X")
        };

        var ok = PowerQueryPreviewWrapper.TryBuildWrappedFormula(
            formula,
            stepName: "Source",
            maxRows: 50,
            maxColumns: 20,
            drillPath: drill,
            out var wrapped,
            out var error
        );

        Assert.True(ok, error);
        Assert.Null(error);
        Assert.Contains("__xlide_maxRows = 50,", wrapped);
        Assert.Contains("__xlide_maxCols = 20,", wrapped);
        Assert.Contains("Table.SelectColumns(__v, __visibleColNames)", wrapped);
        Assert.Contains("Table.Buffer(Table.FirstN(__projected, __xlide_maxRows + 1))", wrapped);
        Assert.Contains("if not __truncatedCols then", wrapped);
        Assert.Contains("Table.Schema(__buffered)", wrapped);
        Assert.Contains("Table.Schema(Table.FirstN(__v, 0))", wrapped);
        Assert.Contains("Splitter.SplitTextByRepeatedLengths(28000)", wrapped);
        Assert.Contains("__xlide_fmtSafe(", wrapped);
        Assert.Contains("List.FirstN(v, 101)", wrapped);
        Assert.Contains("bytes = null", wrapped);
        Assert.Contains("__xlide_fmtDetail(", wrapped);
        Assert.Contains("Record.Field(Table.FirstN(__xlide_d0[Value], 0 + 1){0}, \"Nested\")", wrapped);
        Assert.Contains("Record.Field(__xlide_d1[Value], \"X\")", wrapped);
        Assert.Contains("in\r\n    Source", wrapped);
    }

    [Fact]
    public void TryRewriteForStepHandlesUntrimmedAndQuotedNamesAndRejectsSectionDocuments()
    {
        const string formula = "let\r\n    #\"  Padded  \" = 1,\r\n    Out = #\"  Padded  \"\r\nin\r\n    Out";
        Assert.True(
            PowerQueryPreviewWrapper.TryRewriteForStep(formula, "  Padded  ", out var rewritten1, out var err1)
        );
        Assert.Null(err1);
        Assert.EndsWith("in\r\n    #\"  Padded  \"", rewritten1);

        Assert.True(
            PowerQueryPreviewWrapper.TryRewriteForStep(formula, "#\"  Padded  \"", out var rewritten2, out var err2)
        );
        Assert.Null(err2);
        Assert.EndsWith("in\r\n    #\"  Padded  \"", rewritten2);

        const string sectionDoc = "section Section1;\r\nshared Q = let Source = 1 in Source;";
        Assert.False(PowerQueryPreviewWrapper.TryRewriteForStep(sectionDoc, "Source", out _, out var secErr));
        Assert.Contains("section", secErr, StringComparison.OrdinalIgnoreCase);

        Assert.False(
            PowerQueryPreviewWrapper.TryBuildWrappedFormula(sectionDoc, null, 50, 20, null, out _, out var wrapSecErr)
        );
        Assert.Contains("section", wrapSecErr, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void TryBuildWrappedFormulaRejectsInvalidDrillHops()
    {
        Assert.False(
            PowerQueryPreviewWrapper.TryBuildWrappedFormula(
                "1",
                null,
                50,
                20,
                [new PreviewDrillStep("cell", Row: -1, Column: "A")],
                out _,
                out var err1
            )
        );
        Assert.NotNull(err1);

        Assert.False(
            PowerQueryPreviewWrapper.TryBuildWrappedFormula(
                "1",
                null,
                50,
                20,
                [new PreviewDrillStep("cell", Row: PowerQueryPreviewWrapper.MaxDrillIndex + 1, Column: "A")],
                out _,
                out var errCap
            )
        );
        Assert.NotNull(errCap);

        Assert.False(
            PowerQueryPreviewWrapper.TryBuildWrappedFormula(
                "1",
                null,
                50,
                20,
                [new PreviewDrillStep("item", Index: PowerQueryPreviewWrapper.MaxDrillIndex + 1)],
                out _,
                out var errItemCap
            )
        );
        Assert.NotNull(errItemCap);

        Assert.False(
            PowerQueryPreviewWrapper.TryBuildWrappedFormula(
                "1",
                null,
                50,
                20,
                [new PreviewDrillStep("bogus")],
                out _,
                out var err2
            )
        );
        Assert.NotNull(err2);
    }

    [Fact]
    public void TryRewriteForStepIgnoresLetAndInInsideFieldSelectors()
    {
        var formula = """
            let
                Source = #table({"let", "in"}, {{1, 2}}),
                Filtered = Table.SelectRows(Source, each [let] = 1 and [in] = 2),
                Done = Filtered
            in
                Done
            """;

        var ok = PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Filtered", out var rewritten, out var error);
        Assert.True(ok, error);
        Assert.EndsWith("in\n    Filtered", rewritten.Replace("\r\n", "\n"));
    }

    [Fact]
    public void TryRewriteForStepIgnoresLetAndInRecordKeysWhileTrackingNestedLetValues()
    {
        var formula = """
            let
                Rec = [let = 1, in = 2, nested = let y = 3 in y],
                Done = Rec
            in
                Done
            """;

        var ok = PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Rec", out var rewritten, out var error);
        Assert.True(ok, error);
        Assert.EndsWith("in\n    Rec", rewritten.Replace("\r\n", "\n"));
    }

    [Fact]
    public void TryRewriteForStepDecodesMCharacterEscapeSequencesAndLeavesMalformedEscapesLiteral()
    {
        const string formula = """"
            let
                #"Line1#(cr,lf)Line2#(tab)!" = 1,
                #"A#(#)(lf)B" = 2,
                #"Hex#(00E9,0001F600)Quote""X""" = 3,
                #"Malformed#(bogus)#()#(D800)#(cr,)#(unclosed" = 4,
                Done = #"A#(#)(lf)B"
            in
                Done
            """";

        Assert.True(
            PowerQueryPreviewWrapper.TryRewriteForStep(formula, "Line1\r\nLine2\t!", out var crlfTab, out var err1)
        );
        Assert.Null(err1);
        Assert.EndsWith("#\"Line1#(cr,lf)Line2#(tab)!\"", crlfTab);

        Assert.True(PowerQueryPreviewWrapper.TryRewriteForStep(formula, "A#(lf)B", out var escapedHash, out var err2));
        Assert.Null(err2);
        Assert.EndsWith("#\"A#(#)(lf)B\"", escapedHash);

        Assert.True(
            PowerQueryPreviewWrapper.TryRewriteForStep(
                formula,
                "Hex\u00E9\U0001F600Quote\"X\"",
                out var unicodeStep,
                out var err3
            )
        );
        Assert.Null(err3);
        Assert.EndsWith("#\"Hex#(00E9,0001F600)Quote\"\"X\"\"\"", unicodeStep);

        Assert.True(
            PowerQueryPreviewWrapper.TryRewriteForStep(
                formula,
                "Malformed#(bogus)#()#(D800)#(cr,)#(unclosed",
                out var malformedStep,
                out var err4
            )
        );
        Assert.Null(err4);
        Assert.EndsWith("#\"Malformed#(bogus)#()#(D800)#(cr,)#(unclosed\"", malformedStep);
    }
}
