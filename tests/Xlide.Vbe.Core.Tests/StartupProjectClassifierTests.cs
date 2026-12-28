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

    [Theory]
    [InlineData(@"\\?\C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\personal.xlsm", "personal.xlsm", true)]
    [InlineData(@"\\?\UNC\fileserver\share\XLSTART\Tools.xlam", "Tools.xlam", true)]
    [InlineData(@"\\fileserver\share\\XLSTART//Team.xlsb", "Team.xlsb", true)]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\..\Budget.xlsm", "Budget.xlsm", false)]
    [InlineData(@"C:\Users\Jim\AppData\Roaming\Microsoft\Excel\XLSTART\.\Helper.xlsm", "Helper.xlsm", true)]
    [InlineData(@"C:\Work\PERSONAL.XLSB", "PERSONAL.XLSB", true)]
    [InlineData(@"C:\Work\PERSONAL.XLS", "PERSONAL.XLS", true)]
    [InlineData("   ", "PERSONAL.XLS", true)]
    public void ExcelHandlesExtendedPathsUncTraversalAndLegacyPersonalNames(
        string path,
        string display,
        bool expected
    ) => Assert.Equal(expected, StartupProjectClassifier.IsStartupProject(path, display, "excel"));

    [Fact]
    public void StartupDirectoryCheckRejectsEqualDirectoryPathAndHandlesUncDirectories()
    {
        var dirs = new[] { @"\\fileserver\share\AutoOpen" };

        Assert.True(
            StartupProjectClassifier.IsStartupProject(
                @"\\fileserver\share\AutoOpen\AddIn.xlam",
                "AddIn.xlam",
                "excel",
                dirs
            )
        );
        Assert.False(
            StartupProjectClassifier.IsStartupProject(@"\\fileserver\share\AutoOpen", "AutoOpen", "excel", dirs)
        );
    }

    [Fact]
    public void WordProjectAndOtherHostsHandleEdgeCases()
    {
        Assert.True(
            StartupProjectClassifier.IsStartupProject(
                @"C:\Users\Jim\AppData\Roaming\Microsoft\Templates\Normal.dot",
                "Normal.dot",
                "word"
            )
        );
        Assert.False(StartupProjectClassifier.IsStartupProject(@"C:\Docs\Normal", "Normal", "word"));
        Assert.False(StartupProjectClassifier.IsStartupProject(@"C:\Docs\Global", "Global", "project"));

        var hostDirs = new[] { @"D:\HostStartup" };
        Assert.True(
            StartupProjectClassifier.IsStartupProject(@"D:\HostStartup\Init.ppam", "Init.ppam", "powerpoint", hostDirs)
        );
        Assert.False(StartupProjectClassifier.IsStartupProject(@"D:\Work\Deck.pptm", "Deck.pptm", "powerpoint"));
        Assert.False(StartupProjectClassifier.IsStartupProject(@"D:\Work\Db.accdb", "Db.accdb", "access"));
        Assert.False(StartupProjectClassifier.IsStartupProject(@"D:\Work\Mail.otm", "Mail.otm", "outlook"));
        Assert.False(StartupProjectClassifier.IsStartupProject(@"D:\Work\Other.vba", "Other.vba", null));
    }
}
