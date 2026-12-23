using System.Linq;
using Xlide.Vbe.Core.Sync;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// The half of import/export that needs no Excel: what a file is called, what kind of module it
/// holds, what changed, and what a plan would therefore do.
/// </summary>
public class ModuleSyncTests
{
    private const string DocumentHeader = """
        VERSION 1.0 CLASS
        BEGIN
          MultiUse = -1  'True
        END
        Attribute VB_Name = "Sheet1"
        Attribute VB_Base = "0{00020820-0000-0000-C000-000000000046}"
        Attribute VB_GlobalNameSpace = False
        Attribute VB_Creatable = False
        Attribute VB_PredeclaredId = True
        Attribute VB_Exposed = True
        """;
    private const string ClassHeader = """
        VERSION 1.0 CLASS
        BEGIN
          MultiUse = -1  'True
        END
        Attribute VB_Name = "Account"
        Attribute VB_GlobalNameSpace = False
        Attribute VB_Creatable = False
        Attribute VB_PredeclaredId = False
        Attribute VB_Exposed = False
        """;

    // A UserForm's VB_Base carries the type library AND the instance, which is the only reliable
    // way to tell one from a class without opening the designer.
    private const string UserFormHeader = """
        VERSION 5.00
        Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmMain
           Caption         =   "Main"
        End
        Attribute VB_Name = "FrmMain"
        Attribute VB_Base = "0{C62A69F0-16DC-11CE-9E98-00AA00574A4F}{9A2B7C31-0000-0000-C000-000000000046}"
        Attribute VB_Exposed = False
        """;

    [Fact]
    public void AStandardModuleIsABasAFormIsAFrmAndEverythingElseIsACls()
    {
        Assert.Equal("Helpers.bas", ModuleSync.FileNameFor("Helpers", "standard"));
        Assert.Equal("Account.cls", ModuleSync.FileNameFor("Account", "class"));
        Assert.Equal("Sheet1.cls", ModuleSync.FileNameFor("Sheet1", "document"));

        // A form is a .frm from 2026-08-16: the VBE's own exporter writes one, and only that file
        // names the binary sidecar its controls live in. As a .cls it named a temporary path.
        Assert.Equal("FrmMain.frm", ModuleSync.FileNameFor("FrmMain", "userform"));
        Assert.Equal("FrmMain.form", ModuleSync.DesignFileNameFor("FrmMain"));
    }

    [Fact]
    public void ANameAFileCannotCarryIsMadeIntoOneThatItCan()
    {
        Assert.Equal("a_b.bas", ModuleSync.FileNameFor("a/b", "standard"));
        Assert.Equal("q_.bas", ModuleSync.FileNameFor("q?", "standard"));
    }

    [Fact]
    public void ATrailingDotOrSpaceIsDroppedBecauseWindowsWouldDropItSilently()
    {
        // Left on, the file would be written as "Odd" and looked for as "Odd. ", so an export would
        // report success and the next plan would say the file is missing, for ever.
        Assert.Equal("Odd.bas", ModuleSync.FileNameFor("Odd. ", "standard"));
        Assert.Equal("Odd.cls", ModuleSync.FileNameFor("Odd.", "class"));
    }

    [Fact]
    public void ABasIsAlwaysStandardWhateverItsHeaderSays() =>
        Assert.Equal("standard", ModuleSync.ClassifyFile("Helpers.bas", DocumentHeader));

    [Fact]
    public void AClsWithADocumentClassIdIsADocument() =>
        Assert.Equal("document", ModuleSync.ClassifyFile("Sheet1.cls", DocumentHeader));

    [Fact]
    public void AClsWithTwoGuidsIsAUserForm() =>
        Assert.Equal("userform", ModuleSync.ClassifyFile("FrmMain.cls", UserFormHeader));

    [Fact]
    public void AnOrdinaryClsIsAClass() => Assert.Equal("class", ModuleSync.ClassifyFile("Account.cls", ClassHeader));

    [Fact]
    public void APredeclaredClassIsStillAClass()
    {
        // VB_PredeclaredId is set by document modules AND by any class written in the singleton
        // style. Reading it as proof of a document would refuse to create those, which is how a
        // whole family of library classes stops importing.
        var singleton = ClassHeader.Replace(
            "Attribute VB_PredeclaredId = False",
            "Attribute VB_PredeclaredId = True",
            StringComparison.Ordinal
        );
        Assert.Equal("class", ModuleSync.ClassifyFile("StdArray.cls", singleton));
    }

    [Theory]
    [InlineData("ThisWorkbook")]
    [InlineData("Sheet3")]
    [InlineData("Feuil2")]
    [InlineData("Tabelle1")]
    [InlineData("Hoja1")]
    public void AWellKnownDocumentNameIsADocumentWhenTheHeaderIsNoHelp(string moduleName) =>
        Assert.Equal("document", ModuleSync.ClassifyFile($"{moduleName}.cls", "Option Explicit"));

    [Fact]
    public void TheShownComparisonHasNoHeaderInIt()
    {
        var source = $"{DocumentHeader}\r\nOption Explicit\r\n\r\nSub Go()\r\nEnd Sub\r\n";
        var code = ModuleSync.CodeWithoutHeader(source);

        Assert.StartsWith("Option Explicit", code, StringComparison.Ordinal);
        Assert.DoesNotContain("Attribute VB_Name", code, StringComparison.Ordinal);
        Assert.DoesNotContain("VERSION", code, StringComparison.Ordinal);
        Assert.Contains("Sub Go()", code, StringComparison.Ordinal);
    }

    [Fact]
    public void AFormsDesignerBlockIsNotShownAsCode()
    {
        // A UserForm's file opens with its designer: a BEGIN block of Caption, ClientHeight,
        // StartUpPosition and the rest. None of it is code and none of it is editable here, and it
        // used to be drawn as the first screenful of a form's comparison, because the predicate
        // that hides it and the predicate the shim reads headers with were written separately and
        // only one of them knew about designer properties.
        const string source = """
            VERSION 5.00
            Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmMain
               Caption         =   "Main"
               ClientHeight    =   3000
               StartUpPosition =   1
            End
            Attribute VB_Name = "FrmMain"
            Option Explicit

            Private Sub UserForm_Initialize()
            End Sub
            """;

        var code = ModuleSync.CodeWithoutHeader(source);

        Assert.StartsWith("Option Explicit", code, StringComparison.Ordinal);
        Assert.DoesNotContain("Caption", code, StringComparison.Ordinal);
        Assert.DoesNotContain("StartUpPosition", code, StringComparison.Ordinal);
        Assert.Contains("UserForm_Initialize", code, StringComparison.Ordinal);
    }

    [Fact]
    public void CodeThatMerelyBeginsLikeADesignerLineIsStillCode()
    {
        // The designer words mean something only before the first line of code. A procedure that
        // assigns a Caption is a procedure.
        const string source = """
            Option Explicit

            Sub Go()
                Caption = "hello"
            End Sub
            """;

        var code = ModuleSync.CodeWithoutHeader(source);

        Assert.Contains("    Caption = \"hello\"", code, StringComparison.Ordinal);
    }

    [Fact]
    public void TwoIdenticalFilesCondenseToASingleGap()
    {
        const string four = """
            one
            two
            three
            four
            """;

        var only = Assert.Single(ModuleSync.Condense(ModuleSync.Diff(four, four)));

        Assert.Equal(DiffKind.Gap, only.Kind);
        Assert.Contains("4 identical lines", only.Left, StringComparison.Ordinal);
    }

    [Fact]
    public void AChangeKeepsItsSurroundingsAndDropsTheRest()
    {
        // Two hundred lines differing in one of them: a comparison of the change and its
        // neighbours, not of the file.
        var left = string.Join(
            "\n",
            Enumerable
                .Range(1, 200)
                .Select(n => $"line {n}")
        );
        var right = left.Replace("line 100", "LINE 100", StringComparison.Ordinal);

        var condensed = ModuleSync.Condense(ModuleSync.Diff(left, right), context: 3);

        Assert.Single(condensed, line => line.Kind == DiffKind.Changed);
        Assert.Contains(condensed, line => line.Left == "line 97");
        Assert.Contains(condensed, line => line.Left == "line 103");
        Assert.DoesNotContain(condensed, line => line.Left == "line 50");
        Assert.Equal(2, condensed.Count(line => line.Kind == DiffKind.Gap));
        Assert.True(condensed.Count < 20, $"condensed to {condensed.Count} lines, which is not condensed");
    }

    [Fact]
    public void ASmallComparisonIsLeftWhole()
    {
        // Nothing to gain by breaking up a comparison shorter than the context either side.
        var condensed = ModuleSync.Condense(ModuleSync.Diff("one\ntwo", "one\nTWO"), context: 3);

        Assert.DoesNotContain(condensed, line => line.Kind == DiffKind.Gap);
        Assert.Equal(2, condensed.Count);
    }

    [Fact]
    public void AComparisonWithNothingInCommonIsCappedAndSaysSo()
    {
        // The FIRST export: every module against a file that is not there, so every line is a
        // change and there is no agreement to condense. This is the case that made a plan 15MB.
        var whole = string.Join(
            "\n",
            Enumerable
                .Range(1, 5000)
                .Select(n => $"line {n}")
        );

        var condensed = ModuleSync.Condense(ModuleSync.Diff(whole, string.Empty), most: 400);

        Assert.Equal(401, condensed.Count);
        var last = condensed[^1];
        Assert.Equal(DiffKind.Gap, last.Kind);
        Assert.Contains("4,600 not shown lines", last.Left, StringComparison.Ordinal);
    }

    [Fact]
    public void AProcedureAttributeIsHiddenWhereverItSits()
    {
        var source = "Sub Go()\r\nAttribute Go.VB_Description = \"does it\"\r\n    Beep\r\nEnd Sub\r\n";
        var code = ModuleSync.CodeWithoutHeader(source);

        Assert.DoesNotContain("VB_Description", code, StringComparison.Ordinal);
        Assert.Contains("    Beep", code, StringComparison.Ordinal);
    }

    [Fact]
    public void LineEndingsAreNotADifference()
    {
        Assert.True(ModuleSync.SameText("a\r\nb", "a\nb"));
        Assert.False(ModuleSync.SameText("a\r\nb", "a\r\nc"));
    }

    [Fact]
    public void IdenticalTextComparesAsAllEqual()
    {
        var diff = ModuleSync.Diff("one\ntwo\nthree", "one\ntwo\nthree");
        Assert.All(diff, line => Assert.Equal(DiffKind.Equal, line.Kind));
        Assert.Equal(3, diff.Count);
    }

    [Fact]
    public void ARewrittenLineReadsAsChangedRatherThanAsTwoEdits()
    {
        var diff = ModuleSync.Diff("one\ntwo\nthree", "one\nTWO\nthree");
        var middle = Assert.Single(diff, line => line.Kind != DiffKind.Equal);

        Assert.Equal(DiffKind.Changed, middle.Kind);
        Assert.Equal("two", middle.Left);
        Assert.Equal("TWO", middle.Right);
        Assert.Equal(2, middle.LeftNumber);
        Assert.Equal(2, middle.RightNumber);
    }

    [Fact]
    public void ALineOnlyOnOneSideCarriesOnlyThatSidesNumber()
    {
        var added = ModuleSync
            .Diff("one\nthree", "one\ntwo\nthree")
            .Single(line => line.Kind == DiffKind.Added);
        Assert.Null(added.LeftNumber);
        Assert.Equal(2, added.RightNumber);
        Assert.Equal("two", added.Right);

        var removed = ModuleSync
            .Diff("one\ntwo\nthree", "one\nthree")
            .Single(line => line.Kind == DiffKind.Removed);
        Assert.Equal(2, removed.LeftNumber);
        Assert.Null(removed.RightNumber);
        Assert.Equal("two", removed.Left);
    }

    [Fact]
    public void ExportSeesTheThreeCasesApart()
    {
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [
                new LiveModule("Same", "standard", "Option Explicit"),
                new LiveModule("Different", "standard", "Option Explicit\r\nSub A()\r\nEnd Sub"),
                new LiveModule("Fresh", "class", "Option Explicit")
            ],
            [
                new RepoFile("Same.bas", "Option Explicit"),
                new RepoFile("Different.bas", "Option Explicit")
            ],
            ExportMode.ExportAll
        );

        Assert.Equal(SyncStatus.Unchanged, plan.Items.Single(i => i.ModuleName == "Same").Status);
        Assert.Equal(SyncStatus.WillWrite, plan.Items.Single(i => i.ModuleName == "Different").Status);
        Assert.Equal(SyncStatus.WillCreate, plan.Items.Single(i => i.ModuleName == "Fresh").Status);
        Assert.Equal("Fresh.cls", plan.Items.Single(i => i.ModuleName == "Fresh").FileName);
    }

    [Fact]
    public void AnUnchangedRowIsOfferedButNotTicked()
    {
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [new LiveModule("Same", "standard", "Option Explicit")],
            [new RepoFile("Same.bas", "Option Explicit")],
            ExportMode.ExportAll
        );

        var item = Assert.Single(plan.Items);
        Assert.False(item.Checked);
    }

    [Fact]
    public void ExportOnlyOffersToDeleteWhenAskedToMakeTheFolderMatch()
    {
        LiveModule[] modules = [new LiveModule("Kept", "standard", "Option Explicit")];
        RepoFile[] files =
        [
            new RepoFile("Kept.bas", "Option Explicit"),
            new RepoFile("Gone.bas", "Option Explicit")
        ];

        var leaveAlone = ModuleSync.PlanExport("p", "Book.xlsm", @"C:\out", modules, files, ExportMode.ExportAll);
        Assert.DoesNotContain(leaveAlone.Items, i => i.Status == SyncStatus.WillRemove);

        var trueUp = ModuleSync.PlanExport("p", "Book.xlsm", @"C:\out", modules, files, ExportMode.TrueUp);
        var stale = Assert.Single(trueUp.Items, i => i.Status == SyncStatus.WillRemove);
        Assert.Equal("Gone.bas", stale.FileName);
        Assert.NotNull(stale.Warning);
    }

    [Fact]
    public void AFileThatIsNotAModuleIsNeverStale()
    {
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [],
            [
                new RepoFile("README.md", "notes"),
                new RepoFile("Gone.bas", "Option Explicit")
            ],
            ExportMode.TrueUp
        );

        var stale = Assert.Single(plan.Items);
        Assert.Equal("Gone.bas", stale.FileName);
    }

    [Fact]
    public void ImportUpdatesWhatExistsAndCreatesWhatDoesNot()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [new LiveModule("Existing", "standard", "Option Explicit")],
            [
                new RepoFile("Existing.bas", "Option Explicit\r\nSub A()\r\nEnd Sub"),
                new RepoFile("Brand.bas", "Option Explicit")
            ],
            ImportMode.UpdateOnly
        );

        Assert.Equal(SyncStatus.WillUpdate, plan.Items.Single(i => i.ModuleName == "Existing").Status);
        Assert.Equal(SyncStatus.WillCreate, plan.Items.Single(i => i.ModuleName == "Brand").Status);
    }

    [Fact]
    public void ADocumentThatIsNotInTheProjectIsSkippedRatherThanAttempted()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [new RepoFile("Sheet1.cls", DocumentHeader)],
            ImportMode.UpdateOnly
        );

        var item = Assert.Single(plan.Items);
        Assert.Equal(SyncStatus.SkippingImport, item.Status);
        Assert.True(item.CannotBeCreated);
        Assert.False(item.Checked);
        Assert.NotNull(item.Warning);
        Assert.Single(plan.Warnings);
    }

    [Fact]
    public void ADocumentThatIsInTheProjectIsUpdatedNormally()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [new LiveModule("Sheet1", "document", "Option Explicit")],
            [new RepoFile("Sheet1.cls", $"{DocumentHeader}\r\nOption Explicit\r\nSub A()\r\nEnd Sub")],
            ImportMode.UpdateOnly
        );

        var item = Assert.Single(plan.Items);
        Assert.Equal(SyncStatus.WillUpdate, item.Status);
        Assert.False(item.CannotBeCreated);
        Assert.True(item.Checked);
    }

    [Fact]
    public void ImportTrueUpNeverOffersToDeleteADocumentOrAForm()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [
                new LiveModule("Orphan", "standard", "Option Explicit"),
                new LiveModule("ThisWorkbook", "document", "Option Explicit"),
                new LiveModule("FrmMain", "userform", "Option Explicit")
            ],
            [],
            ImportMode.TrueUpStandardClass
        );

        var removals = plan.Items
            .Where(i => i.Status == SyncStatus.WillRemove)
            .ToList();
        var only = Assert.Single(removals);
        Assert.Equal("Orphan", only.ModuleName);
    }

    [Fact]
    public void AFileThatWouldNotReadIsReportedRatherThanTreatedAsEmpty()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [new LiveModule("Locked", "standard", "Option Explicit")],
            [new RepoFile("Locked.bas", string.Empty, "the file is in use by another program")],
            ImportMode.UpdateOnly
        );

        var item = Assert.Single(plan.Items);
        Assert.Equal(SyncStatus.ReadError, item.Status);
        Assert.False(item.Checked);
        Assert.Equal("the file is in use by another program", item.Warning);
    }

    [Fact]
    public void RowsThatDoSomethingComeFirst()
    {
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [
                new LiveModule("Zebra", "standard", "changed"),
                new LiveModule("Alpha", "standard", "same")
            ],
            [
                new RepoFile("Alpha.bas", "same"),
                new RepoFile("Zebra.bas", "was")
            ],
            ExportMode.ExportAll
        );

        Assert.Equal("Zebra", plan.Items[0].ModuleName);
        Assert.Equal("Alpha", plan.Items[1].ModuleName);
    }

    [Fact]
    public void ModesAreReadLenientlyAndDefaultToTheSafeOne()
    {
        Assert.Equal(ExportMode.TrueUp, ModuleSync.ExportModeFrom("trueUp"));
        Assert.Equal(ExportMode.TrueUp, ModuleSync.ExportModeFrom("TRUE-UP"));
        Assert.Equal(ExportMode.ExportAll, ModuleSync.ExportModeFrom("exportAll"));
        Assert.Equal(ExportMode.ExportAll, ModuleSync.ExportModeFrom(null));
        Assert.Equal(ExportMode.ExportAll, ModuleSync.ExportModeFrom("nonsense"));

        Assert.Equal(ImportMode.TrueUpStandardClass, ModuleSync.ImportModeFrom("trueUpStandardClass"));
        Assert.Equal(ImportMode.UpdateOnly, ModuleSync.ImportModeFrom(null));
        Assert.Equal(ImportMode.UpdateOnly, ModuleSync.ImportModeFrom("nonsense"));
    }

    [Fact]
    public void APayloadIsTheRawTextSoWhatIsWrittenRoundTrips()
    {
        var full = $"{ClassHeader}\r\nOption Explicit\r\n";
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [new LiveModule("Account", "class", full)],
            [],
            ExportMode.ExportAll
        );

        // The shown comparison hides the header; the payload must not, or the exported file would
        // lose the attributes and come back as a different kind of module.
        Assert.Equal(full, Assert.Single(plan.Items).PayloadSource);
    }

    /*
     * A FORM'S DESIGN IS A FILE OF ITS OWN.
     *
     * A UserForm exported as code alone cannot be put back - Excel writes its controls into a
     * binary .frx - so a form in source control was half a form. The markup is the design as text,
     * and it rides as a second row so the developer can see it, tick it and diff it.
     */
    private const string FormMarkup = "Form Entry \"Quarter\" size 360x320\r\n"
        + "    CommandButton OkButton \"Start\" at 262,250 size 72x24\r\n";
    private const string FormCode = "Option Explicit\r\n";

    [Fact]
    public void AFormExportsItsDesignBesideItsCode()
    {
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [new LiveModule("Entry", "userform", $"{ClassHeader}\r\n{FormCode}", FormMarkup)],
            [],
            ExportMode.ExportAll
        );

        var code = Assert.Single(plan.Items, item => item.FileName == "Entry.frm");
        var design = Assert.Single(plan.Items, item => item.FileName == "Entry.form");

        Assert.False(code.IsDesign);
        Assert.True(design.IsDesign);
        Assert.Equal(SyncStatus.WillCreate, design.Status);
        Assert.Equal(FormMarkup, design.PayloadSource);
    }

    [Fact]
    public void ADesignAlreadyOnDiskIsUnchangedRatherThanRewritten()
    {
        var plan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [new LiveModule("Entry", "userform", $"{ClassHeader}\r\n{FormCode}", FormMarkup)],
            [new RepoFile("Entry.form", FormMarkup)],
            ExportMode.ExportAll
        );

        Assert.Equal(SyncStatus.Unchanged, Assert.Single(plan.Items, one => one.IsDesign).Status);
    }

    [Fact]
    public void ADesignFileImportsAsAnApplyToTheFormItNames()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [new LiveModule("Entry", "userform", $"{ClassHeader}\r\n{FormCode}", "Form Entry\r\n")],
            [new RepoFile("Entry.form", FormMarkup)],
            ImportMode.UpdateOnly
        );

        var design = Assert.Single(plan.Items, one => one.IsDesign);
        Assert.Equal(SyncStatus.WillUpdate, design.Status);
        Assert.Equal("Entry", design.ModuleName);
        Assert.Equal(FormMarkup, design.PayloadSource);
    }

    [Fact]
    public void ADesignWhoseFormIsMissingIsRefusedRatherThanGuessedAt()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [],
            [new RepoFile("Entry.form", FormMarkup)],
            ImportMode.UpdateOnly
        );

        var design = Assert.Single(plan.Items, one => one.IsDesign);
        Assert.Equal(SyncStatus.SkippingImport, design.Status);
        Assert.True(design.CannotBeCreated);
        Assert.Contains("Add the form first", design.Warning);
    }

    /*
     * IMPORT CREATES A FORM, 2026-08-16. The pair the VBE's own exporter writes is what its
     * importer reads, so the refusal that stood here for months - "a UserForm's designer is not
     * in this file" - was only ever true of the code file alone.
     */
    private const string ExportedForm = """
        VERSION 5.00
        Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmMain
           Caption         =   "Main"
           OleObjectBlob   =   "FrmMain.frx":0000
        End
        Attribute VB_Name = "FrmMain"
        Attribute VB_GlobalNameSpace = False
        Option Explicit
        """;

    [Fact]
    public void AFormArrivesWithItsSidecarAndIsCreatedRatherThanSkipped()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [
                new RepoFile("FrmMain.frm", ExportedForm),
                new RepoFile("FrmMain.frx", string.Empty)
            ],
            ImportMode.UpdateOnly
        );

        var item = Assert.Single(plan.Items);
        Assert.Equal(SyncStatus.WillCreate, item.Status);
        Assert.False(item.CannotBeCreated);
        Assert.True(item.Checked);
        Assert.Contains("binary sidecar", item.Warning);
        Assert.Empty(plan.Warnings);
    }

    [Fact]
    public void TheSharedPlannersClsNamingStillReadsAsAForm()
    {
        // The companion editor writes a form's code as `.cls` (xlide_vscode#21) where this product
        // writes `.frm`. Same bytes, two names - so the TEXT decides, not the extension.
        Assert.Equal("userform", ModuleSync.ClassifyFile("FrmMain.cls", ExportedForm));

        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [
                new RepoFile("FrmMain.cls", ExportedForm),
                new RepoFile("FrmMain.frx", string.Empty)
            ],
            ImportMode.UpdateOnly
        );

        Assert.Equal(SyncStatus.WillCreate, Assert.Single(plan.Items).Status);
    }

    [Fact]
    public void AFormWithoutItsSidecarIsRefusedByTheNameOfTheFileItWants()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [new RepoFile("FrmMain.frm", ExportedForm)],
            ImportMode.UpdateOnly
        );

        var item = Assert.Single(plan.Items);
        Assert.Equal(SyncStatus.SkippingImport, item.Status);
        Assert.True(item.CannotBeCreated);
        Assert.Contains("FrmMain.frx", item.Warning);
        Assert.Contains("FrmMain.frx", Assert.Single(plan.Warnings));
    }

    [Fact]
    public void ADesignBesideAnArrivingFormIsOfferedUntickedBecauseTheBinaryIsAuthoritative()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [
                new RepoFile("FrmMain.frm", ExportedForm),
                new RepoFile("FrmMain.frx", string.Empty),
                new RepoFile("FrmMain.form", FormMarkup)
            ],
            ImportMode.UpdateOnly
        );

        var design = Assert.Single(plan.Items, one => one.IsDesign);
        Assert.Equal(SyncStatus.WillUpdate, design.Status);

        // The guard: the sidecar carries every control and the markup's list is TOTAL, so
        // applying the text on top can only take things away when the two disagree.
        Assert.False(design.Checked);
        Assert.Contains("would be removed", design.Warning);
    }

    [Fact]
    public void ASidecarIsNeverARowOfItsOwn()
    {
        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [
                new RepoFile("FrmMain.frm", ExportedForm),
                new RepoFile("FrmMain.frx", string.Empty)
            ],
            ImportMode.UpdateOnly
        );

        Assert.DoesNotContain(plan.Items, one => one.FileName.EndsWith(".frx"));
    }

    [Fact]
    public void AnImportStripsTheOneTerminatorTheExportAppended()
    {
        // The file the export writes: the header, the code, and one trailing newline. The module
        // it came from had no empty last line, and must not gain one on the way back.
        var file = "Attribute VB_Name = \"Ledger\"\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n";

        Assert.Equal("Option Explicit\nSub A()\nEnd Sub", ModuleSync.BodyForImport(file));

        // A module that genuinely ended with an empty line keeps it: its file carries two.
        var withBlank = "Attribute VB_Name = \"Ledger\"\r\nSub A()\r\nEnd Sub\r\n\r\n";
        Assert.Equal("Sub A()\nEnd Sub\n", ModuleSync.BodyForImport(withBlank));

        // And a file with no terminator at all is written as it is.
        Assert.Equal("Sub A()\nEnd Sub", ModuleSync.BodyForImport("Attribute VB_Name = \"L\"\r\nSub A()\r\nEnd Sub"));
    }

    [Fact]
    public void ModelessUserFormHeaderPropertiesAndTrailingSpaceEndAreStripped()
    {
        var exported = string.Join(
            "\r\n",
            "VERSION 5.00",
            "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ModelessForm ",
            "   Caption         =   \"Progress\"",
            "   ClientHeight    =   1200",
            "   ClientLeft      =   120",
            "   ClientTop       =   465",
            "   ClientWidth     =   3600",
            "   OleObjectBlob   =   \"ModelessForm.frx\":0000",
            "   ShowModal       =   0   'False",
            "   TypeInfoVer     =   12",
            "   StartUpPosition =   1  'CenterOwner",
            "End ",
            "Attribute VB_Name = \"ModelessForm\"",
            "Attribute VB_GlobalNameSpace = False",
            "Attribute VB_Creatable = False",
            "Attribute VB_PredeclaredId = True",
            "Attribute VB_Exposed = False",
            "Option Explicit",
            "Private Sub UserForm_Initialize()",
            "End Sub",
            ""
        );

        Assert.Equal("Option Explicit\nPrivate Sub UserForm_Initialize()\nEnd Sub", ModuleSync.BodyForImport(exported));
        Assert.True(ModuleSync.SameCode(exported, "Option Explicit\r\nPrivate Sub UserForm_Initialize()\r\nEnd Sub"));
    }

    [Fact]
    public void DiffPreservesOptimalLcsOnEqualScoreTies()
    {
        var diff = ModuleSync.Diff("A\nB", "B\nA");
        Assert.Contains(diff, row => row.Kind == DiffKind.Equal && row.Left == "B" && row.Right == "B");
        Assert.DoesNotContain(diff, row => row.Kind == DiffKind.Changed);
    }

    [Fact]
    public void SameTextAndIdenticalMatchAcrossMixedLineEndings()
    {
        Assert.True(ModuleSync.SameText("a\r\nb\rc\n", "a\nb\nc\r\n"));
        Assert.False(ModuleSync.SameText("a\nb", "a\nb\n"));
        Assert.Empty(ModuleSync.Identical(string.Empty));
        Assert.Equal("4 identical lines", Assert.Single(ModuleSync.Identical("a\r\nb\rc\n")).Left);
    }

    [Fact]
    public void TrueUpExportRemovesStaleFormDesignsAndSidecarsWhileKeepingLiveOnes()
    {
        var modules = new[]
        {
            new LiveModule(
                "LiveForm",
                "userform",
                "VERSION 5.00\r\nOleObjectBlob = \"LiveForm.frx\":0000\r\n",
                "<Form Name=\"LiveForm\" />\n"
            )
        };
        var folderFiles = new[]
        {
            new RepoFile("LiveForm.frm", "VERSION 5.00\r\nOleObjectBlob = \"LiveForm.frx\":0000\r\n"),
            new RepoFile("LiveForm.form", "<Form Name=\"LiveForm\" />\n"),
            new RepoFile("LiveForm.frx", string.Empty),
            new RepoFile("OldForm.frm", "VERSION 5.00\r\n"),
            new RepoFile("OldForm.form", "<Form Name=\"OldForm\" />\n"),
            new RepoFile("OldForm.frx", string.Empty)
        };

        var plan = ModuleSync.PlanExport("p1", "Book1", @"C:\repo", modules, folderFiles, ExportMode.TrueUp);
        var removed = plan.Items
            .Where(i => i.Status == SyncStatus.WillRemove)
            .Select(i => i.FileName)
            .OrderBy(n => n)
            .ToArray();
        Assert.Equal(["OldForm.form", "OldForm.frm", "OldForm.frx"], removed);
    }

    [Fact]
    public void ClassCodeMentioningFormGuidOrOleObjectBlobDoesNotMisclassifyOrDemandSidecar()
    {
        var classSource = string.Join(
            "\r\n",
            "VERSION 1.0 CLASS",
            "BEGIN",
            "  MultiUse = -1  'True",
            "END",
            "Attribute VB_Name = \"Parser\"",
            "Option Explicit",
            "Public Const FORM_GUID As String = \"{C62A69F0-16DC-11CE-9E98-00AA00574A4F}\"",
            "Public Const SAMPLE As String = \"OleObjectBlob = \"\"Fake.frx\"\":0000\"",
            ""
        );

        Assert.Equal("class", ModuleSync.ClassifyFile("Parser.cls", classSource));

        var importPlan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [],
            [new RepoFile("Parser.cls", classSource)],
            ImportMode.UpdateOnly
        );

        var imported = Assert.Single(importPlan.Items);
        Assert.Equal("class", imported.ModuleKind);
        Assert.Equal(SyncStatus.WillCreate, imported.Status);
        Assert.True(imported.Checked);
        Assert.Empty(importPlan.Warnings);
    }

    [Fact]
    public void PlanExportSurfacesRepoFileReadErrorsInsteadOfOverwriting()
    {
        var live = new[] { new LiveModule("Entry", "userform", $"{ClassHeader}\r\n{FormCode}", FormMarkup) };
        var folder = new[]
        {
            new RepoFile("Entry.frm", string.Empty, "Access denied"),
            new RepoFile("Entry.form", string.Empty, "Locked by another process")
        };

        var plan = ModuleSync.PlanExport("p", "Book.xlsm", @"C:\out", live, folder, ExportMode.ExportAll);
        var code = Assert.Single(plan.Items, one => one.FileName == "Entry.frm");
        var design = Assert.Single(plan.Items, one => one.FileName == "Entry.form");

        Assert.Equal(SyncStatus.ReadError, code.Status);
        Assert.False(code.Checked);
        Assert.Equal("Access denied", code.Warning);
        Assert.Empty(code.Diff);

        Assert.Equal(SyncStatus.ReadError, design.Status);
        Assert.False(design.Checked);
        Assert.Equal("Locked by another process", design.Warning);
        Assert.Empty(design.Diff);
    }

    [Fact]
    public void PlanExportAndImportSkipDiffRowsWhenIncludeDiffsIsFalse()
    {
        var live = new[]
        {
            new LiveModule("Mod1", "standard", "Attribute VB_Name = \"Mod1\"\r\nSub A()\r\n    x = 2\r\nEnd Sub\r\n"),
            new LiveModule("Entry", "userform", $"{ClassHeader}\r\nSub B()\r\nEnd Sub\r\n", FormMarkup)
        };
        var folder = new[]
        {
            new RepoFile("Mod1.bas", "Attribute VB_Name = \"Mod1\"\r\nSub A()\r\n    x = 1\r\nEnd Sub\r\n"),
            new RepoFile("Entry.frm", $"{ClassHeader}\r\nSub Old()\r\nEnd Sub\r\n"),
            new RepoFile("Entry.form", "Form Entry\r\n")
        };

        var exportFull = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            live,
            folder,
            ExportMode.ExportAll,
            includeDiffs: true
        );
        var exportLight = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            live,
            folder,
            ExportMode.ExportAll,
            includeDiffs: false
        );
        Assert.Equal(exportFull.Items.Count, exportLight.Items.Count);
        Assert.All(exportFull.Items, item => Assert.NotEmpty(item.Diff));
        Assert.All(exportLight.Items, item => Assert.Empty(item.Diff));

        for (var i = 0; i < exportFull.Items.Count; i++)
        {
            Assert.Equal(exportFull.Items[i].Status, exportLight.Items[i].Status);
            Assert.Equal(exportFull.Items[i].PayloadSource, exportLight.Items[i].PayloadSource);
        }

        var importFull = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            live,
            folder,
            ImportMode.UpdateOnly,
            includeDiffs: true
        );
        var importLight = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            live,
            folder,
            ImportMode.UpdateOnly,
            includeDiffs: false
        );
        Assert.Equal(importFull.Items.Count, importLight.Items.Count);
        Assert.All(importFull.Items, item => Assert.NotEmpty(item.Diff));
        Assert.All(importLight.Items, item => Assert.Empty(item.Diff));
    }

    [Fact]
    public void MergeExportedWithBodyPreservesClassModuleAndMemberAttributes()
    {
        var exported = "VERSION 1.0 CLASS\r\n"
            + "BEGIN\r\n"
            + "  MultiUse = -1  'True\r\n"
            + "END\r\n"
            + "Attribute VB_Name = \"CalculationItem\"\r\n"
            + "Attribute VB_GlobalNameSpace = False\r\n"
            + "Attribute VB_Creatable = False\r\n"
            + "Attribute VB_PredeclaredId = False\r\n"
            + "Attribute VB_Exposed = False\r\n"
            + "Attribute VB_Description = \"Class details\"\r\n"
            + "'@ModuleDescription \"Class details\"\r\n"
            + "Option Explicit\r\n"
            + "\r\n"
            + "'@VariableDescription \"Whether included.\"\r\n"
            + "Private IncludeAnalysis As Boolean\r\n"
            + "Attribute IncludeAnalysis.VB_VarDescription = \"Whether included.\"\r\n"
            + "\r\n"
            + "'@Description \"Gets whether included.\"\r\n"
            + "Public Property Get Include() As Boolean\r\n"
            + "Attribute Include.VB_Description = \"Gets whether included.\"\r\n"
            + "    Include = IncludeAnalysis\r\n"
            + "End Property\r\n";

        var body = "'@ModuleDescription \"Class details\"\r\n"
            + "Option Explicit\r\n"
            + "\r\n"
            + "'@VariableDescription \"Whether included.\"\r\n"
            + "Private IncludeAnalysis As Boolean\r\n"
            + "\r\n"
            + "'@Description \"Gets whether included.\"\r\n"
            + "Public Property Get Include() As Boolean\r\n"
            + "    Include = IncludeAnalysis\r\n"
            + "End Property";

        var merged = ModuleSync.MergeExportedWithBody(exported, body, "CalculationItem");

        Assert.Equal(exported, merged);
    }

    [Fact]
    public void MergeExportedWithBodyPreservesStandardModuleDescriptionMemberAttributesAndUnicode()
    {
        var exported = "Attribute VB_Name = \"ExampleModule\"\r\n"
            + "Attribute VB_Description = \"Example Description\"\r\n"
            + "Option Explicit\r\n"
            + "\r\n"
            + "Public Sub Greet()\r\n"
            + "Attribute Greet.VB_Description = \"Says hello\"\r\n"
            + "    Debug.Print \"???\"\r\n"
            + "End Sub\r\n";

        var body = "Option Explicit\r\n"
            + "\r\n"
            + "Public Sub Greet()\r\n"
            + "    Debug.Print \"こんにちは\"\r\n"
            + "End Sub";

        var merged = ModuleSync.MergeExportedWithBody(exported, body, "ExampleModule");

        Assert.Contains("Attribute VB_Name = \"ExampleModule\"\r\n", merged);
        Assert.Contains("Attribute VB_Description = \"Example Description\"\r\n", merged);
        Assert.Contains("Attribute Greet.VB_Description = \"Says hello\"\r\n", merged);
        Assert.Contains("Debug.Print \"こんにちは\"", merged);
        Assert.DoesNotContain("???", merged);
    }

    [Fact]
    public void FolderAnnotationSetInsertsUpdatesAndRemovesAfterHeaders()
    {
        var withHeader = "Attribute VB_Name = \"Mod1\"\r\nOption Explicit\r\n\r\nPublic Sub Go()\r\nEnd Sub\r\n";
        var inserted = Xlide.Vbe.Core.Vba.FolderAnnotation.Set(withHeader, "Core.Util");
        Assert.Equal(
            "Attribute VB_Name = \"Mod1\"\r\n'@Folder(\"Core.Util\")\r\nOption Explicit\r\n\r\nPublic Sub Go()\r\nEnd Sub\r\n",
            inserted
        );

        var updated = Xlide.Vbe.Core.Vba.FolderAnnotation.Set(
            "Attribute VB_Name = \"Mod1\"\n'@Folder(Old.Place)\nOption Explicit\n",
            "New.Home"
        );
        Assert.Equal("Attribute VB_Name = \"Mod1\"\n'@Folder(\"New.Home\")\nOption Explicit\n", updated);

        var removed = Xlide.Vbe.Core.Vba.FolderAnnotation.Set(updated, null);
        Assert.Equal("Attribute VB_Name = \"Mod1\"\nOption Explicit\n", removed);
    }

    [Fact]
    public void PlanExportHonorsFolderAnnotationsAndTrueUpDeletesMovedPaths()
    {
        var live = new[]
        {
            new LiveModule(
                "ModA",
                "standard",
                "Attribute VB_Name = \"ModA\"\r\n'@Folder(\"Core.Util\")\r\nOption Explicit\r\n"
            ),
            new LiveModule("ModRoot", "standard", "Attribute VB_Name = \"ModRoot\"\r\nOption Explicit\r\n")
        };
        var onDisk = new[]
        {
            new RepoFile(
                "Legacy/ModA.bas",
                "Attribute VB_Name = \"ModA\"\r\n'@Folder(\"Legacy\")\r\nOption Explicit\r\n"
            ),
            new RepoFile("ModRoot.bas", "Attribute VB_Name = \"ModRoot\"\r\nOption Explicit\r\n")
        };

        var foldersPlan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            live,
            onDisk,
            ExportMode.TrueUp,
            folderLayout: FolderLayout.Folders
        );
        Assert.Contains(
            foldersPlan.Items,
            item => item.FileName == "Core/Util/ModA.bas" && item.Status == SyncStatus.WillCreate
        );
        Assert.Contains(
            foldersPlan.Items,
            item => item.FileName == "Legacy/ModA.bas" && item.Status == SyncStatus.WillRemove
        );
        Assert.Contains(
            foldersPlan.Items,
            item => item.FileName == "ModRoot.bas" && item.Status == SyncStatus.Unchanged
        );

        var flatPlan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            live,
            [],
            ExportMode.ExportAll,
            folderLayout: FolderLayout.Flat
        );
        Assert.Contains(flatPlan.Items, item => item.FileName == "ModA.bas" && item.Status == SyncStatus.WillCreate);
    }

    [Fact]
    public void FolderSegmentSanitizationBlocksTraversalAndPrefixesReservedNames() =>
        Assert.Equal(
            ["_CON", "Safe_Name", "_LPT1"],
            ModuleSync.FolderPathToSegments(".. . CON . Safe:Name . LPT1 . .")
        );

    [Fact]
    public void PlanImportFlagsDuplicateModuleNamesAcrossSubfoldersAndProtectsLiveModuleOnTrueUp()
    {
        var live = new[]
        {
            new LiveModule("SharedMod", "standard", "Attribute VB_Name = \"SharedMod\"\r\nOption Explicit\r\n")
        };
        var onDisk = new[]
        {
            new RepoFile(
                "Core/SharedMod.bas",
                "Attribute VB_Name = \"SharedMod\"\r\n'@Folder(\"Core\")\r\nOption Explicit\r\n"
            ),
            new RepoFile(
                "Legacy/SharedMod.bas",
                "Attribute VB_Name = \"SharedMod\"\r\n'@Folder(\"Legacy\")\r\nOption Explicit\r\n"
            )
        };

        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            live,
            onDisk,
            ImportMode.TrueUpStandardClass,
            folderLayout: FolderLayout.Folders
        );

        Assert.Equal(2, plan.Items.Count);
        Assert.All(plan.Items, item =>
        {
            Assert.Equal(SyncStatus.SkippingImport, item.Status);
            Assert.False(item.Checked);
            Assert.True(item.CannotBeCreated);
        });
        Assert.DoesNotContain(plan.Items, item => item.Status == SyncStatus.WillRemove);
        Assert.NotEmpty(plan.Warnings);
    }

    [Fact]
    public void PlanImportDetectsFolderAnnotationMismatch()
    {
        var live = new[]
        {
            new LiveModule(
                "Helper",
                "standard",
                "Attribute VB_Name = \"Helper\"\r\n'@Folder(\"Old\")\r\nOption Explicit\r\n"
            )
        };
        var onDisk = new[]
        {
            new RepoFile(
                "Core/Util/Helper.bas",
                "Attribute VB_Name = \"Helper\"\r\n'@Folder(\"Old\")\r\nOption Explicit\r\n"
            )
        };

        var plan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            live,
            onDisk,
            ImportMode.UpdateOnly,
            folderLayout: FolderLayout.Folders
        );
        var item = Assert.Single(plan.Items);

        Assert.True(item.FolderAnnotationMismatch);
        Assert.Equal("Core.Util", item.DiskFolder);
        Assert.Equal("Old", item.AnnotatedFolder);
        Assert.Equal(SyncStatus.WillUpdate, item.Status);
        Assert.True(item.Checked);
    }

    [Fact]
    public void DerivedDiffWithHeadersMatchesFullDiffAcrossHeaderAndBodyChanges()
    {
        var liveSource =
            $"{ClassHeader}\r\nOption Explicit\r\n\r\nPublic Sub Work()\r\n    Debug.Print 1\r\nEnd Sub\r\n";
        var diskHeader = ClassHeader.Replace(
            "Attribute VB_Exposed = False",
            "Attribute VB_Exposed = True",
            StringComparison.Ordinal
        );
        var diskSource =
            $"{diskHeader}\r\nOption Explicit\r\n\r\nPublic Sub Work()\r\n    Debug.Print 2\r\nEnd Sub\r\n";

        var exportPlan = ModuleSync.PlanExport(
            "p",
            "Book.xlsm",
            @"C:\out",
            [new LiveModule("Account", "class", liveSource)],
            [new RepoFile("Account.cls", diskSource)],
            ExportMode.ExportAll
        );
        var exportItem = Assert.Single(exportPlan.Items);
        Assert.Equal(
            ModuleSync.Diff(ModuleSync.CodeWithoutHeader(liveSource), ModuleSync.CodeWithoutHeader(diskSource)),
            exportItem.Diff
        );
        Assert.Equal(ModuleSync.Diff(liveSource, diskSource), exportItem.DiffWithHeaders);

        var importPlan = ModuleSync.PlanImport(
            "p",
            "Book.xlsm",
            @"C:\in",
            [new LiveModule("Account", "class", liveSource)],
            [new RepoFile("Account.cls", diskSource)],
            ImportMode.UpdateOnly
        );
        var importItem = Assert.Single(importPlan.Items);
        Assert.Equal(
            ModuleSync.Diff(ModuleSync.CodeWithoutHeader(diskSource), ModuleSync.CodeWithoutHeader(liveSource)),
            importItem.Diff
        );
        Assert.Equal(ModuleSync.Diff(diskSource, liveSource), importItem.DiffWithHeaders);
    }
}
