using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class StartupProjectClassifierTests
{
    [Theory]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\personal.xlsm", "personal.xlsm")]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\PERSONAL.XLSB", "PERSONAL.XLSB")]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\MyUtilities.xlam", "MyUtilities.xlam")]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\Subfolder\Helper.xls", "Helper.xls")]
    [InlineData(@"C:\Program Files\Microsoft Office\root\Office16\XLSTART\CorpTools.xlam", "CorpTools.xlam")]
    [InlineData(@"c:/users/jim/appdata/roaming/microsoft/excel/xlstart/custom.xlsb", "custom.xlsb")]
    public void ExcelMatchesAnyFileInsideXlstartRegardlessOfNameOrExtension(string path, string display) =>
        Assert.True(StartupProjectClassifier.IsStartupProject(path, display, "excel"));

    [Theory]
    [InlineData(@"C:\Work\XLSTART.xlsm", "XLSTART.xlsm")]
    [InlineData(@"C:\Work\MyXLSTART\Budget.xlsm", "Budget.xlsm")]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART2\Budget.xlsm", "Budget.xlsm")]
    [InlineData(@"C:\Work\personal.xlsm", "personal.xlsm")]
    public void ExcelDoesNotMatchRegularWorkbooksOutsideXlstart(string path, string display) =>
        Assert.False(
            StartupProjectClassifier.IsStartupProject(
                path,
                display,
                "excel",
                [@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART"]
            )
        );

    [Fact]
    public void ExcelMatchesCustomAlternateStartupDirectory()
    {
        var dirs = new[] { @"D:\Shared\ExcelAutoOpen\" };

        Assert.True(
            StartupProjectClassifier.IsStartupProject(
                @"D:\Shared\ExcelAutoOpen\TeamMacros.xlsm",
                "TeamMacros.xlsm",
                "excel",
                dirs
            )
        );
        Assert.False(
            StartupProjectClassifier.IsStartupProject(
                @"D:\Shared\ExcelAutoOpen2\TeamMacros.xlsm",
                "TeamMacros.xlsm",
                "excel",
                dirs
            )
        );
    }

    [Fact]
    public void ExcelFallbackMatchesPersonalXlsbWithoutSavedPath()
    {
        Assert.True(StartupProjectClassifier.IsStartupProject(null, "PERSONAL.XLSB", "excel"));
        Assert.False(StartupProjectClassifier.IsStartupProject(null, "PERSONAL.XLSB", "word"));
        Assert.False(StartupProjectClassifier.IsStartupProject(null, "PERSONAL.XLSB", "access"));
    }

    [Theory]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Word\STARTUP\Macros.dotm", "Macros.dotm")]
    [InlineData(@"C:\Program Files\Microsoft Office\root\Office16\STARTUP\Corp.dotm", "Corp.dotm")]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Templates\Normal.dotm", "Normal.dotm")]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Templates\NormalEmail.dotm", "NormalEmail.dotm")]
    [InlineData(null, "Normal")]
    public void WordMatchesStartupTemplatesAndNormalTemplate(string? path, string display) =>
        Assert.True(StartupProjectClassifier.IsStartupProject(path, display, "word"));

    [Theory]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\MS Project\16\1033\Global.mpt", "Global.mpt")]
    [InlineData(null, "Global")]
    public void ProjectMatchesGlobalTemplate(string? path, string display)
    {
        Assert.True(StartupProjectClassifier.IsStartupProject(path, display, "project"));
        Assert.False(StartupProjectClassifier.IsStartupProject(path, display, "excel"));
    }

    [Fact]
    public void VisioMatchesConfiguredStartupDirectoriesAndRelativePaths()
    {
        var dirs = new[] { @"D:\Visio\Startup\..\Startup" };

        Assert.True(
            StartupProjectClassifier.IsStartupProject(
                @"D:\Visio\Startup\StencilTools.vsdm",
                "StencilTools.vsdm",
                "visio",
                dirs
            )
        );
        Assert.False(
            StartupProjectClassifier.IsStartupProject(@"D:\Visio\Other\Diagram.vsdm", "Diagram.vsdm", "visio", dirs)
        );
    }

    [Fact]
    public void WordDoesNotMatchRegularDocuments()
    {
        Assert.False(StartupProjectClassifier.IsStartupProject(@"C:\Docs\Proposal.docm", "Proposal.docm", "word"));
        Assert.False(
            StartupProjectClassifier.IsStartupProject(
                @"C:\Users\Jim\AppData\Roaming\Microsoft\Templates\Normal.dotm",
                "Normal.dotm",
                "excel"
            )
        );
    }
}
