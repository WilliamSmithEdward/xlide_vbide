using Xlide.Vbe.Core.Ribbon;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>A workbook opened from OneDrive names itself by URL; its ribbon is in the local file behind it.</summary>
public class SyncedPathTests
{
    private static readonly (string, string)[] Roots =
    [
        ("https://d.docs.live.net/abc123", @"C:\Users\me\OneDrive"),
        ("https://contoso.sharepoint.com/sites/Team/Shared Documents", @"C:\Users\me\Contoso\Team - Documents"),
        ("https://contoso.sharepoint.com/sites/Team", @"C:\Users\me\Contoso\Team"),
    ];

    [Fact]
    public void ALocalPathIsItself() =>
        Assert.Equal(@"D:\work\Book.xlsm", SyncedPath.ToLocal(@"D:\work\Book.xlsm", Roots));

    [Fact]
    public void APersonalOneDriveAddressIsItsFolder() =>
        Assert.Equal(@"C:\Users\me\OneDrive\Documents\My Book.xlsm",
            SyncedPath.ToLocal("https://d.docs.live.net/abc123/Documents/My%20Book.xlsm", Roots));

    [Fact]
    public void TheLongestRootWins() =>
        Assert.Equal(@"C:\Users\me\Contoso\Team - Documents\Plan.xlsm",
            SyncedPath.ToLocal("https://contoso.sharepoint.com/sites/Team/Shared Documents/Plan.xlsm", Roots));

    [Fact]
    public void AnAddressNoRootHoldsIsNoFile() =>
        Assert.Null(SyncedPath.ToLocal("https://elsewhere.example/Book.xlsm", Roots));

    [Fact]
    public void AnAddressCannotClimbOutOfItsRoot() =>
        Assert.Null(SyncedPath.ToLocal("https://d.docs.live.net/abc123/../../Windows/win.ini", Roots));
}
