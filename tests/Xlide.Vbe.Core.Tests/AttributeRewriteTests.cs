using System.Linq;
using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>
/// Reading attributes out of an export and writing them back in. The rewrite is about to be
/// imported over the developer's module, so what it leaves alone matters as much as what it
/// sets: every case here checks the whole text, not the one line.
/// </summary>
public class AttributeRewriteTests
{
    private const string Crlf = "\r\n";

    private static string Lines(params string[] lines) => string.Join(Crlf, lines);

    private static readonly string ClassExport = Lines(
        "VERSION 1.0 CLASS",
        "BEGIN",
        "  MultiUse = -1  'True",
        "END",
        "Attribute VB_Name = \"Bag\"",
        "Attribute VB_GlobalNameSpace = False",
        "Attribute VB_Creatable = False",
        "Attribute VB_PredeclaredId = False",
        "Attribute VB_Exposed = False",
        "Option Explicit",
        "",
        "Private items As Collection",
        "",
        "Public Function Item(ByVal index As Long) As Variant",
        "Attribute Item.VB_UserMemId = 0",
        "    Item = items(index)",
        "End Function",
        "",
        "Public Function NewEnum() As IUnknown",
        "Attribute NewEnum.VB_UserMemId = -4",
        "Attribute NewEnum.VB_Description = \"Walks the items.\"",
        "    Set NewEnum = items.[_NewEnum]",
        "End Function",
        ""
    );

    [Fact]
    public void TheAttributesOfAnExportAreRead()
    {
        var read = ModuleAttributes.Read(ClassExport);

        Assert.Equal("Bag", read.Name);
        Assert.Null(read.Description);
        Assert.False(read.PredeclaredId);
        Assert.False(read.Exposed);
        Assert.Equal(0, read.Member("Item").UserMemId);
        Assert.Equal(-4, read.Member("NewEnum").UserMemId);
        Assert.Equal("Walks the items.", read.Member("NewEnum").Description);
        Assert.True(read.Member("Nothing").IsEmpty);
    }

    [Fact]
    public void AHotkeyAndADoubledQuoteAndAVariableDescriptionAreRead()
    {
        var read = ModuleAttributes.Read(
            Lines(
                "Attribute VB_Name = \"Macros\"",
                "Attribute VB_Description = \"He said \"\"hi\"\"\"",
                "Public Count As Long",
                "Attribute Count.VB_VarDescription = \"How many.\"",
                "Public Sub Run()",
                "Attribute Run.VB_ProcData.VB_Invoke_Func = \"D\\n14\"",
                "End Sub"
            )
        );

        Assert.Equal("He said \"hi\"", read.Description);
        Assert.Equal("D", read.Member("Run").Hotkey);
        Assert.Equal("How many.", read.VariableDescriptions["Count"]);
        Assert.Null(read.PredeclaredId);
    }

    [Fact]
    public void ApplyingWritesEveryAnnotatedAttributeAndNothingElse()
    {
        var code = Lines(
            "'@ModuleDescription(\"A bag.\")",
            "'@PredeclaredId",
            "Option Explicit",
            "",
            "'@VariableDescription(\"The items.\")",
            "Private items As Collection",
            "",
            "'@DefaultMember",
            "'@Description(\"One item.\")",
            "Public Function Item(ByVal index As Long) As Variant",
            "    Item = items(index)",
            "End Function",
            "",
            "'@Enumerator",
            "Public Function NewEnum() As IUnknown",
            "    Set NewEnum = items.[_NewEnum]",
            "End Function",
            ""
        );
        var export = Lines(
            "VERSION 1.0 CLASS",
            "BEGIN",
            "  MultiUse = -1  'True",
            "END",
            "Attribute VB_Name = \"Bag\"",
            "Attribute VB_GlobalNameSpace = False",
            "Attribute VB_Creatable = False",
            "Attribute VB_PredeclaredId = False",
            "Attribute VB_Exposed = False",
            "'@ModuleDescription(\"A bag.\")",
            "'@PredeclaredId",
            "Option Explicit",
            "",
            "'@VariableDescription(\"The items.\")",
            "Private items As Collection",
            "",
            "'@DefaultMember",
            "'@Description(\"One item.\")",
            "Public Function Item(ByVal index As Long) As Variant",
            "    Item = items(index)",
            "End Function",
            "",
            "'@Enumerator",
            "Public Function NewEnum() As IUnknown",
            "Attribute NewEnum.VB_UserMemId = -4",
            "    Set NewEnum = items.[_NewEnum]",
            "End Function",
            ""
        );

        var result = AttributeRewriter.Apply(export, AttributeAnnotations.Read(code));

        Assert.Empty(result.Skipped);
        Assert.Equal(
            Lines(
                "VERSION 1.0 CLASS",
                "BEGIN",
                "  MultiUse = -1  'True",
                "END",
                "Attribute VB_Name = \"Bag\"",
                "Attribute VB_GlobalNameSpace = False",
                "Attribute VB_Creatable = False",
                "Attribute VB_PredeclaredId = True",
                "Attribute VB_Exposed = False",
                "Attribute VB_Description = \"A bag.\"",
                "'@ModuleDescription(\"A bag.\")",
                "'@PredeclaredId",
                "Option Explicit",
                "",
                "'@VariableDescription(\"The items.\")",
                "Private items As Collection",
                "Attribute items.VB_VarDescription = \"The items.\"",
                "",
                "'@DefaultMember",
                "'@Description(\"One item.\")",
                "Public Function Item(ByVal index As Long) As Variant",
                "Attribute Item.VB_Description = \"One item.\"",
                "Attribute Item.VB_UserMemId = 0",
                "    Item = items(index)",
                "End Function",
                "",
                "'@Enumerator",
                "Public Function NewEnum() As IUnknown",
                "Attribute NewEnum.VB_UserMemId = -4",
                "    Set NewEnum = items.[_NewEnum]",
                "End Function",
                ""
            ),
            result.Text
        );
        Assert.Equal(4, result.Changes.Count(change => change.From is null));
        Assert.Contains(
            result.Changes,
            change => change.Attribute == "VB_PredeclaredId" && change.From == "False" && change.To == "True"
        );

        // Applying again changes nothing: the second run is the proof the first was complete.
        var again = AttributeRewriter.Apply(result.Text, AttributeAnnotations.Read(code));
        Assert.Empty(again.Changes);
        Assert.Equal(result.Text, again.Text);
    }

    [Fact]
    public void AnAnnotationAboveASpecificPropertyLegLandsOnThatLeg()
    {
        var code = Lines(
            "Option Explicit",
            "Public Property Get Total() As Long",
            "End Property",
            "'@Description(\"Sets it.\")",
            "Public Property Let Total(ByVal v As Long)",
            "End Property"
        );
        var export = Lines(
            "Attribute VB_Name = \"M\"",
            "Option Explicit",
            "Public Property Get Total() As Long",
            "End Property",
            "'@Description(\"Sets it.\")",
            "Public Property Let Total(ByVal v As Long)",
            "End Property"
        );

        var result = AttributeRewriter.Apply(export, AttributeAnnotations.Read(code));

        Assert.Equal(
            Lines(
                "Attribute VB_Name = \"M\"",
                "Option Explicit",
                "Public Property Get Total() As Long",
                "End Property",
                "'@Description(\"Sets it.\")",
                "Public Property Let Total(ByVal v As Long)",
                "Attribute Total.VB_Description = \"Sets it.\"",
                "End Property"
            ),
            result.Text
        );
    }

    [Fact]
    public void AContinuedHeaderTakesItsAttributeAfterItsLastLine()
    {
        var code = Lines(
            "'@Description(\"Long.\")",
            "Public Sub Go(ByVal a As Long, _",
            "    ByVal b As Long)",
            "End Sub"
        );
        var export = Lines(
            "Attribute VB_Name = \"M\"",
            "'@Description(\"Long.\")",
            "Public Sub Go(ByVal a As Long, _",
            "    ByVal b As Long)",
            "End Sub"
        );

        var result = AttributeRewriter.Apply(export, AttributeAnnotations.Read(code));

        Assert.Equal(
            Lines(
                "Attribute VB_Name = \"M\"",
                "'@Description(\"Long.\")",
                "Public Sub Go(ByVal a As Long, _",
                "    ByVal b As Long)",
                "Attribute Go.VB_Description = \"Long.\"",
                "End Sub"
            ),
            result.Text
        );
    }

    [Fact]
    public void AContinuedDeclarationTakesItsDescriptionAfterItsLastLine()
    {
        // The attribute line under a declaration split with an underscore has to follow the
        // whole statement; inserted after the first line it would sit inside it.
        var export = Lines(
            "Attribute VB_Name = \"Totals\"",
            "Option Explicit",
            "Private total _",
            "    As Long",
            "Public Sub Go()",
            "End Sub",
            ""
        );
        var annotations = new ModuleAnnotations(
            [new Annotation(AnnotationKind.VariableDescription, 2, "The running total.", "total", 3)],
            []
        );

        var result = AttributeRewriter.Apply(export, annotations);

        Assert.Equal(
            Lines(
                "Attribute VB_Name = \"Totals\"",
                "Option Explicit",
                "Private total _",
                "    As Long",
                "Attribute total.VB_VarDescription = \"The running total.\"",
                "Public Sub Go()",
                "End Sub",
                ""
            ),
            result.Text
        );
        Assert.Single(result.Changes);
    }

    [Fact]
    public void AnArrayVariableTakesADescription()
    {
        var export = Lines("Attribute VB_Name = \"Store\"", "Private items() As Variant", "");
        var annotations = new ModuleAnnotations(
            [new Annotation(AnnotationKind.VariableDescription, 1, "Everything held.", "items", 1)],
            []
        );

        var result = AttributeRewriter.Apply(export, annotations);

        Assert.Contains(
            "Private items() As Variant" + Crlf + "Attribute items.VB_VarDescription = \"Everything held.\"",
            result.Text,
            System.StringComparison.Ordinal
        );
        Assert.Empty(result.Skipped);
    }

    [Fact]
    public void AStandardModuleCannotTakePredeclaredIdAndSaysSo()
    {
        var code = Lines("'@PredeclaredId", "Option Explicit");
        var export = Lines("Attribute VB_Name = \"M\"", "'@PredeclaredId", "Option Explicit");

        var result = AttributeRewriter.Apply(export, AttributeAnnotations.Read(code));

        Assert.Equal(export, result.Text);
        Assert.Empty(result.Changes);
        Assert.Contains("VB_PredeclaredId", Assert.Single(result.Skipped));
    }

    [Fact]
    public void RemovingTakesOneAttributeAwayAndLeavesTheRest()
    {
        var predeclared = ClassExport.Replace(
            "Attribute VB_PredeclaredId = False",
            "Attribute VB_PredeclaredId = True"
        );

        var offPredeclared = AttributeRewriter.Remove(predeclared, AnnotationKind.PredeclaredId, null);
        Assert.Equal(ClassExport, offPredeclared.Text);

        var noEnumerator = AttributeRewriter.Remove(ClassExport, AnnotationKind.Enumerator, "NewEnum");
        Assert.DoesNotContain("NewEnum.VB_UserMemId", noEnumerator.Text);
        Assert.Contains("NewEnum.VB_Description", noEnumerator.Text);
        Assert.Contains("Item.VB_UserMemId = 0", noEnumerator.Text);

        var noDescription = AttributeRewriter.Remove(ClassExport, AnnotationKind.Description, "NewEnum");
        Assert.DoesNotContain("VB_Description", noDescription.Text);
        Assert.Equal(
            "NewEnum: VB_Description removed",
            noDescription.Changes
                .Single()
                .ToString()
        );
    }

    [Fact]
    public void ALineEndingIsKeptAsItCame()
    {
        var export = "Attribute VB_Name = \"M\"\n'@Description(\"x\")\nPublic Sub Go()\nEnd Sub\n";
        var result = AttributeRewriter.Apply(
            export,
            AttributeAnnotations.Read("'@Description(\"x\")\nPublic Sub Go()\nEnd Sub\n")
        );

        Assert.Equal(
            "Attribute VB_Name = \"M\"\n'@Description(\"x\")\nPublic Sub Go()\nAttribute Go.VB_Description = \"x\"\nEnd Sub\n",
            result.Text
        );
    }

    [Fact]
    public void RemovingMemberAttributeFindsItOnLaterPropertyLeg()
    {
        var export = Lines(
            "Attribute VB_Name = \"Box\"",
            "Public Property Get Value() As Long",
            "End Property",
            "Public Property Let Value(ByVal v As Long)",
            "Attribute Value.VB_Description = \"Sets the value.\"",
            "End Property",
            ""
        );

        var result = AttributeRewriter.Remove(export, AnnotationKind.Description, "Value", occurrence: 0);

        Assert.DoesNotContain("VB_Description", result.Text);
        Assert.Single(result.Changes);
        Assert.Empty(result.Skipped);
    }

    [Fact]
    public void BomPrefixedAndHeaderlessModulesDoNotScanHeaderIntoProcedureBodies()
    {
        var bomExport = "\uFEFF"
            + Lines(
                "Attribute VB_Name = \"Mod1\"",
                "'@ModuleDescription(\"Bom desc\")",
                "Public Sub Run()",
                "    End",
                "End Sub",
                ""
            );
        var bomApplied = AttributeRewriter.Apply(
            bomExport,
            AttributeAnnotations.Read("'@ModuleDescription(\"Bom desc\")\r\nPublic Sub Run()\r\n    End\r\nEnd Sub\r\n")
        );
        Assert.Empty(bomApplied.Skipped);
        Assert.Contains("Attribute VB_Name = \"Mod1\"\r\nAttribute VB_Description = \"Bom desc\"", bomApplied.Text);

        var headerless = Lines(
            "Option Explicit",
            "'@ModuleDescription(\"Should skip\")",
            "Public Sub Run()",
            "    End",
            "End Sub",
            ""
        );
        var skipped = AttributeRewriter.Apply(headerless, AttributeAnnotations.Read(headerless));
        Assert.DoesNotContain("Attribute VB_Description", skipped.Text);
        Assert.NotEmpty(skipped.Skipped);
    }

    [Fact]
    public void MovingOrRemovingPropertyLegAttributesLeavesNoDuplicatesAcrossLegs()
    {
        var export = Lines(
            "Attribute VB_Name = \"Box\"",
            "Public Property Get Value() As Long",
            "Attribute Value.VB_Description = \"Old leg\"",
            "End Property",
            "'@Description(\"New leg\")",
            "Public Property Let Value(ByVal v As Long)",
            "End Property",
            ""
        );
        var code = Lines(
            "Public Property Get Value() As Long",
            "End Property",
            "'@Description(\"New leg\")",
            "Public Property Let Value(ByVal v As Long)",
            "End Property",
            ""
        );

        var moved = AttributeRewriter.Apply(export, AttributeAnnotations.Read(code));
        Assert.DoesNotContain("Old leg", moved.Text);
        Assert.Contains("Attribute Value.VB_Description = \"New leg\"", moved.Text);

        var duplicated = Lines(
            "Attribute VB_Name = \"Box\"",
            "Public Property Get Value() As Long",
            "Attribute Value.VB_Description = \"Leg 1\"",
            "End Property",
            "Public Property Let Value(ByVal v As Long)",
            "Attribute Value.VB_Description = \"Leg 2\"",
            "End Property",
            ""
        );
        var removed = AttributeRewriter.Remove(duplicated, AnnotationKind.Description, "Value", occurrence: 0);
        Assert.DoesNotContain("VB_Description", removed.Text);
    }

    [Fact]
    public void ConstDeclareAndUserFormAnnotationsRewriteCleanly()
    {
        var basCode = Lines(
            "Option Explicit",
            "'@VariableDescription \"Default language.\"",
            "Private Const LANG_NEUTRAL As Long = &H0",
            "'@Description \"Starts GDI+.\"",
            "'#Remarks \"Win32 API\"",
            "Private Declare PtrSafe Function GdiplusStartup Lib \"gdiplus\" (token As LongPtr) As Long",
            ""
        );
        var basExport = "Attribute VB_Name = \"WinApi\"" + Crlf + basCode;

        var basResult = AttributeRewriter.Apply(basExport, AttributeAnnotations.Read(basCode));
        Assert.Empty(basResult.Skipped);
        Assert.Contains(
            "Private Const LANG_NEUTRAL As Long = &H0"
                + Crlf
                + "Attribute LANG_NEUTRAL.VB_VarDescription = \"Default language.\"",
            basResult.Text
        );
        Assert.Contains(
            "Private Declare PtrSafe Function GdiplusStartup Lib \"gdiplus\" (token As LongPtr) As Long"
                + Crlf
                + "Attribute GdiplusStartup.VB_Description = \"Starts GDI+.\"",
            basResult.Text
        );

        var frmCode = Lines(
            "'@ModuleDescription \"About dialog.\"",
            "Option Explicit",
            "'@Description \"Init form.\"",
            "Private Sub UserForm_Initialize()",
            "End Sub",
            ""
        );
        var frmExport = Lines(
            "VERSION 5.00",
            "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} AboutDialog",
            "   OleObjectBlob   =   \"AboutDialog.frx\":0000",
            "End",
            "Attribute VB_Name = \"AboutDialog\"",
            "Attribute VB_PredeclaredId = True",
            "Attribute VB_Exposed = False"
        )
            + Crlf
            + frmCode;

        var frmResult = AttributeRewriter.Apply(frmExport, AttributeAnnotations.Read(frmCode));
        Assert.Empty(frmResult.Skipped);
        Assert.Contains("OleObjectBlob   =   \"AboutDialog.frx\":0000", frmResult.Text);
        Assert.Contains(
            "Attribute VB_Exposed = False" + Crlf + "Attribute VB_Description = \"About dialog.\"",
            frmResult.Text
        );
        Assert.Contains(
            "Private Sub UserForm_Initialize()"
                + Crlf
                + "Attribute UserForm_Initialize.VB_Description = \"Init form.\"",
            frmResult.Text
        );
    }
}
