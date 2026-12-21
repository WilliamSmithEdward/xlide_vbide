using Xlide.Vbe.Core.Names;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// Defined names as Excel's object model gave them back in a live probe (2026-12-20): what the
/// Names editor hides, how it reads a scope, and what it writes.
/// </summary>
public class WorkbookNamesTests
{
    [Theory]
    [InlineData("_xlfn.LAMBDA")]
    [InlineData("_xlfn._xlws.PY")]
    [InlineData("_xlpm.x")]
    [InlineData("_xleta.MAP")]
    [InlineData("Sheet1!_xlpm.y")]
    public void NamesExcelMakesForItselfAreHidden(string name) => Assert.True(WorkbookNames.IsInternal(name));

    [Theory]
    [InlineData("TaxRate")]
    [InlineData("Sheet1!LocalRange")]
    [InlineData("_MyPrivateName")]
    [InlineData("Print_Area")]
    public void NamesPeopleMadeAreShown(string name) => Assert.False(WorkbookNames.IsInternal(name));

    [Theory]
    [InlineData("TaxRate", null, "TaxRate")]
    [InlineData("Sheet1!LocalRange", "Sheet1", "LocalRange")]
    [InlineData("'My Sheet'!Total", "My Sheet", "Total")]
    [InlineData("'Bob''s'!Total", "Bob's", "Total")]
    [InlineData("'Unclosed!Total", null, "'Unclosed!Total")]
    public void AScopeIsReadOffTheFullName(string full, string? scope, string name)
    {
        var split = WorkbookNames.SplitScope(full);
        Assert.Equal(scope, split.Scope);
        Assert.Equal(name, split.Name);
    }

    [Theory]
    [InlineData(null, "Total", "Total")]
    [InlineData("Sheet1", "Total", "Sheet1!Total")]
    [InlineData("My Sheet", "Total", "'My Sheet'!Total")]
    [InlineData("Bob's", "Total", "'Bob''s'!Total")]
    [InlineData("2024", "Total", "'2024'!Total")]
    public void AScopeIsWrittenTheWayExcelWritesIt(string? scope, string name, string full)
    {
        Assert.Equal(full, WorkbookNames.QualifiedName(scope, name));
        var back = WorkbookNames.SplitScope(full);
        Assert.Equal(scope, back.Scope);
        Assert.Equal(name, back.Name);
    }

    [Theory]
    [InlineData("=LAMBDA(x, x * (1 + TaxRate))", DefinedNameKind.Lambda)]
    [InlineData("=lambda (x,\n  x+1)", DefinedNameKind.Lambda)]
    [InlineData("=0.2", DefinedNameKind.Constant)]
    [InlineData("=-1.5E3", DefinedNameKind.Constant)]
    [InlineData("=\"VAT \"\"standard\"\"\"", DefinedNameKind.Constant)]
    [InlineData("=TRUE", DefinedNameKind.Constant)]
    [InlineData("={1,2;3,4}", DefinedNameKind.Constant)]
    [InlineData("=Sheet1!$B$1:$B$10", DefinedNameKind.Range)]
    [InlineData("='My Sheet'!$A:$A", DefinedNameKind.Range)]
    [InlineData("=Sheet1!$1:$3", DefinedNameKind.Range)]
    [InlineData("=Sheet1!$A$1,Sheet1!$C$3:$D$4", DefinedNameKind.Range)]
    [InlineData("=[Book2.xlsx]Data!$A$1", DefinedNameKind.Range)]
    [InlineData("=OFFSET(Sheet1!$A$1,0,0,COUNTA(Sheet1!$A:$A),1)", DefinedNameKind.Formula)]
    [InlineData("=Table1[Amount]", DefinedNameKind.Formula)]
    [InlineData("=SUM(1,2)", DefinedNameKind.Formula)]
    [InlineData("=Sheet1!#REF!", DefinedNameKind.Broken)]
    [InlineData("", DefinedNameKind.Formula)]
    public void ADefinitionSaysWhatItHolds(string refersTo, DefinedNameKind kind) =>
        Assert.Equal(kind, WorkbookNames.Classify(refersTo));

    [Fact]
    public void WhatIsTypedIsWrittenWithExcelsLineBreaksAndAnEqualsSign()
    {
        Assert.Equal("=LAMBDA(x,\n  x + 1)", WorkbookNames.ForWrite("=LAMBDA(x,\r\n  x + 1)\r\n\r\n"));
        Assert.Equal("=0.2", WorkbookNames.ForWrite("  0.2"));
        Assert.Equal("=SUM(A1:A3)", WorkbookNames.ForWrite("\n=SUM(A1:A3)"));
        Assert.Null(WorkbookNames.ForWrite("   \r\n "));
        Assert.Null(WorkbookNames.ForWrite(null));
    }
}
