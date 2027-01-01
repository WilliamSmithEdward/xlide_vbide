using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class ProjectDisplayNameTests
{
    [Theory]
    [InlineData("vbaproject#24ce5821b58", "vbaproject")]
    [InlineData("my_project#1a2b3c4d", "my_project")]
    [InlineData("proj1#abcd", "proj1")]
    public void StripsSyntheticComIdentitySuffix(string projectId, string expected)
    {
        Assert.Equal(expected, ProjectDisplayName.FromIdentity(projectId));
        Assert.True(ProjectDisplayName.TryStripSyntheticComSuffix(projectId, out var stripped));
        Assert.Equal(expected, stripped);
    }

    [Theory]
    [InlineData("Cafe #1.xlsm")]
    [InlineData("Café '27 (Test) #1.xlsm")]
    [InlineData("Budget #2027.xlsm")]
    [InlineData("Report #ABCD.xlsm")]
    [InlineData("Book #12345")]
    [InlineData("Book1")]
    [InlineData("DebugFixture.xlsm")]
    public void PreservesWorkbookDisplayNamesContainingHash(string displayName)
    {
        Assert.Equal(displayName, ProjectDisplayName.FromIdentity(displayName));
        Assert.False(ProjectDisplayName.TryStripSyntheticComSuffix(displayName, out _));
    }

    [Theory]
    [InlineData(@"C:\Temp\Dir #1\Cafe #1.xlsm", "Cafe #1.xlsm")]
    [InlineData(@"C:\Users\William\Café '27 (Test) #1.xlsm", "Café '27 (Test) #1.xlsm")]
    public void ExtractsFileNameFromPathsContainingHash(string fullPath, string expected) =>
        Assert.Equal(expected, ProjectDisplayName.FromIdentity(fullPath));
}
