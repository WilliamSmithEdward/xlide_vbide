using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class ExcelDispatchIdsTests
{
    private const int DispEUnknownName = unchecked((int)0x80020006);
    private const int EFail = unchecked((int)0x80004005);

    [Fact]
    public void BrokenDocumentDispatchHrMatchesVbaError40036()
    {
        Assert.Equal(unchecked((int)0x800A9C64), ExcelDispatchIds.BrokenDocumentDispatchHr);
        Assert.Equal(-1, ExcelDispatchIds.UnknownDispId);
    }

    [Fact]
    public void ResolveDispIdReturnsResolvedValueOnSuccess()
    {
        Assert.Equal(298, ExcelDispatchIds.ResolveDispId(0, 298, fallbackDispId: 999));
        Assert.Equal(0, ExcelDispatchIds.ResolveDispId(1, 0, fallbackDispId: 999));
    }

    [Fact]
    public void ResolveDispIdUsesFallbackStrictlyOn0x800A9C64()
    {
        Assert.Equal(
            ExcelDispatchIds.Workbook.Saved,
            ExcelDispatchIds.ResolveDispId(
                ExcelDispatchIds.BrokenDocumentDispatchHr,
                ExcelDispatchIds.UnknownDispId,
                ExcelDispatchIds.Workbook.Saved
            )
        );

        Assert.Equal(
            ExcelDispatchIds.UnknownDispId,
            ExcelDispatchIds.ResolveDispId(
                DispEUnknownName,
                ExcelDispatchIds.UnknownDispId,
                ExcelDispatchIds.Workbook.Saved
            )
        );

        Assert.Equal(
            ExcelDispatchIds.UnknownDispId,
            ExcelDispatchIds.ResolveDispId(EFail, ExcelDispatchIds.UnknownDispId, ExcelDispatchIds.Workbook.Saved)
        );

        Assert.Equal(
            ExcelDispatchIds.UnknownDispId,
            ExcelDispatchIds.ResolveDispId(
                ExcelDispatchIds.BrokenDocumentDispatchHr,
                ExcelDispatchIds.UnknownDispId,
                fallbackDispId: null
            )
        );
    }

    [Theory]
    [InlineData("Name", 110)]
    [InlineData("name", 110)]
    [InlineData("Saved", 298)]
    [InlineData("SAVED", 298)]
    [InlineData("Save", 283)]
    [InlineData("Path", 291)]
    [InlineData("ReadOnly", 296)]
    [InlineData("readonly", 296)]
    [InlineData("FullName", 289)]
    [InlineData("AutoSaveOn", 3232)]
    [InlineData("CodeName", 1373)]
    [InlineData("Sheets", 485)]
    [InlineData("Worksheets", 494)]
    [InlineData("Queries", 3186)]
    [InlineData("Connections", 2513)]
    [InlineData("CustomXMLParts", 2530)]
    [InlineData("Model", 3059)]
    [InlineData("ProtectStructure", 588)]
    [InlineData("ActiveSheet", 307)]
    [InlineData("Activate", 304)]
    [InlineData("Close", 277)]
    public void WorkbookFallbackResolvesVerifiedExcelDispIdsOnBrokenDocumentHr(string member, int expectedDispId)
    {
        Assert.Equal(
            expectedDispId,
            ExcelDispatchIds.TryResolveWorkbookFallback(ExcelDispatchIds.BrokenDocumentDispatchHr, member)
        );
        Assert.Null(ExcelDispatchIds.TryResolveWorkbookFallback(DispEUnknownName, member));
        Assert.Null(ExcelDispatchIds.TryResolveWorkbookFallback(0, member));
        Assert.Null(ExcelDispatchIds.TryResolveWorkbookFallback(EFail, member));
    }

    [Theory]
    [InlineData("Name", 110)]
    [InlineData("CodeName", 1373)]
    [InlineData("codename", 1373)]
    [InlineData("Visible", 558)]
    [InlineData("Index", 486)]
    [InlineData("ListObjects", 2259)]
    [InlineData("Range", 197)]
    [InlineData("Delete", 117)]
    [InlineData("Activate", 304)]
    public void SheetFallbackResolvesVerifiedExcelDispIdsOnBrokenDocumentHr(string member, int expectedDispId)
    {
        Assert.Equal(
            expectedDispId,
            ExcelDispatchIds.TryResolveSheetFallback(ExcelDispatchIds.BrokenDocumentDispatchHr, member)
        );
        Assert.Null(ExcelDispatchIds.TryResolveSheetFallback(DispEUnknownName, member));
        Assert.Null(ExcelDispatchIds.TryResolveSheetFallback(0, member));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("NonExistentMember")]
    [InlineData("AutoSaveOn")]
    public void SheetFallbackRejectsUnknownAndWorkbookOnlyMembers(string? member) =>
        Assert.Null(ExcelDispatchIds.TryResolveSheetFallback(ExcelDispatchIds.BrokenDocumentDispatchHr, member));

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("NonExistentMember")]
    [InlineData("ListObjects")]
    public void WorkbookFallbackRejectsUnknownAndSheetOnlyMembers(string? member) =>
        Assert.Null(ExcelDispatchIds.TryResolveWorkbookFallback(ExcelDispatchIds.BrokenDocumentDispatchHr, member));
}
