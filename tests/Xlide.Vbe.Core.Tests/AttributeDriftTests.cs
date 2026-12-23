using System.Globalization;
using System.Linq;
using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

/// <summary>Where annotations and attributes disagree, in both directions, and where neither can be asked.</summary>
public class AttributeDriftTests
{
    private static string Lines(params string[] lines) => string.Join("\r\n", lines) + "\r\n";

    private static readonly string Code = Lines(
        "'@PredeclaredId",
        "Option Explicit",
        "'@Description(\"One.\")",
        "Public Function Item() As Long",
        "End Function",
        "Public Function NewEnum() As IUnknown",
        "End Function"
    );

    private static AttributeSet Actual(
        bool predeclared,
        string? itemDescription,
        int? newEnumId,
        string? moduleDescription = null
    ) =>
        ModuleAttributes.Read(
            Lines(
                "Attribute VB_Name = \"Bag\"",
                $"Attribute VB_PredeclaredId = {predeclared}",
                "Attribute VB_Exposed = False",
                moduleDescription is null ? string.Empty : $"Attribute VB_Description = \"{moduleDescription}\"",
                "Public Function Item() As Long",
                itemDescription is null ? string.Empty : $"Attribute Item.VB_Description = \"{itemDescription}\"",
                "End Function",
                "Public Function NewEnum() As IUnknown",
                newEnumId is null ? string.Empty : $"Attribute NewEnum.VB_UserMemId = {newEnumId}",
                "End Function"
            )
        );

    [Fact]
    public void InSyncIsSilent()
    {
        var drift = AttributeDrift.Between(
            Code,
            AttributeAnnotations.Read(Code),
            Actual(true, "One.", null),
            "class",
            "Bag"
        );

        Assert.Empty(drift);
    }

    [Fact]
    public void AnAnnotationWithoutItsAttributeIsNotApplied()
    {
        var drift = AttributeDrift.Between(
            Code,
            AttributeAnnotations.Read(Code),
            Actual(false, "Other.", null),
            "class",
            "Bag"
        );

        Assert.Collection(
            drift,
            one =>
            {
                Assert.Equal(DriftKind.AnnotationNotApplied, one.Kind);
                Assert.Equal(1, one.Line);
                Assert.Equal(
                    "'@PredeclaredId is not applied: Bag has VB_PredeclaredId = False. Save to apply it, or use the quick fix.",
                    one.Message
                );
                Assert.Equal("annotation-not-applied", one.Code);
                Assert.Equal("warning", one.Severity);
            },
            one =>
            {
                Assert.Equal(DriftKind.AnnotationNotApplied, one.Kind);
                Assert.Equal(3, one.Line);
                Assert.Contains("Bag.Item has VB_Description = \"Other.\"", one.Message);
                Assert.Equal("Item", one.Target);
            }
        );
    }

    [Fact]
    public void AnAttributeWithoutItsAnnotationIsReportedOnTheMemberItBelongsTo()
    {
        var drift = AttributeDrift.Between(
            Code,
            AttributeAnnotations.Read(Code),
            Actual(true, "One.", -4, "A bag."),
            "class",
            "Bag"
        );

        Assert.Collection(
            drift,
            one =>
            {
                Assert.Equal(DriftKind.AttributeNotAnnotated, one.Kind);
                Assert.Equal(1, one.Line);
                Assert.Equal("Bag has VB_Description = \"A bag.\" but no '@ModuleDescription annotation.", one.Message);
                Assert.Equal("info", one.Severity);
            },
            one =>
            {
                Assert.Equal(DriftKind.AttributeNotAnnotated, one.Kind);
                Assert.Equal(6, one.Line);
                Assert.Equal(
                    "NewEnum has VB_UserMemId = -4 (the enumerator) but no '@Enumerator annotation.",
                    one.Message
                );
                Assert.Equal(AnnotationKind.Enumerator, one.Annotation);
                Assert.Equal("NewEnum", one.Target);
            }
        );
    }

    [Fact]
    public void AnUnknownActualReportsEveryAnnotationAsUnconfirmedAndAsksNothingBackwards()
    {
        var drift = AttributeDrift.Between(Code, AttributeAnnotations.Read(Code), null, "class", "Bag");

        Assert.Equal(2, drift.Count);
        Assert.All(drift, one => Assert.Equal(DriftKind.AnnotationNotApplied, one.Kind));
        Assert.All(drift, one => Assert.Contains("the saved workbook does not include Bag yet", one.Message));
    }

    [Fact]
    public void ADocumentModuleCannotBeImportedAndReportsInformationalNotApplicable()
    {
        var drift = AttributeDrift.Between(Code, AttributeAnnotations.Read(Code), null, "document", "Sheet1");

        Assert.Equal(2, drift.Count);
        Assert.All(drift, one =>
        {
            Assert.Equal(DriftKind.AnnotationNotApplicable, one.Kind);
            Assert.Equal("info", one.Severity);
        });
        Assert.Contains("cannot be imported", drift[0].Message);
    }

    [Fact]
    public void AUserFormAcceptsModuleAndMemberDescriptionsWhileRefusingClassOnlyFlags()
    {
        var formCode = Lines(
            "'@ModuleDescription \"About dialog.\"",
            "'@PredeclaredId",
            "Option Explicit",
            "'@Description \"Initializes form.\"",
            "Private Sub UserForm_Initialize()",
            "End Sub"
        );

        var drift = AttributeDrift.Between(
            formCode,
            AttributeAnnotations.Read(formCode),
            null,
            "userform",
            "AboutDialog"
        );

        Assert.Collection(
            drift,
            one =>
            {
                Assert.Equal(DriftKind.AnnotationNotApplied, one.Kind);
                Assert.Equal(AnnotationKind.ModuleDescription, one.Annotation);
            },
            one =>
            {
                Assert.Equal(DriftKind.AnnotationNotApplicable, one.Kind);
                Assert.Contains("only applies to class modules", one.Message);
            },
            one =>
            {
                Assert.Equal(DriftKind.AnnotationNotApplied, one.Kind);
                Assert.Equal(AnnotationKind.Description, one.Annotation);
                Assert.Equal("UserForm_Initialize", one.Target);
            }
        );

        var synced = ModuleAttributes.Read(
            Lines(
                "VERSION 5.00",
                "Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} AboutDialog",
                "   OleObjectBlob   =   \"AboutDialog.frx\":0000",
                "End",
                "Attribute VB_Name = \"AboutDialog\"",
                "Attribute VB_PredeclaredId = True",
                "Attribute VB_Exposed = False",
                "Attribute VB_Description = \"About dialog.\"",
                "Private Sub UserForm_Initialize()",
                "Attribute UserForm_Initialize.VB_Description = \"Initializes form.\"",
                "End Sub"
            )
        );
        var cleanFormCode = Lines(
            "'@ModuleDescription \"About dialog.\"",
            "Option Explicit",
            "'@Description \"Initializes form.\"",
            "Private Sub UserForm_Initialize()",
            "End Sub"
        );

        Assert.Empty(
            AttributeDrift.Between(
                cleanFormCode,
                AttributeAnnotations.Read(cleanFormCode),
                synced,
                "userform",
                "AboutDialog"
            )
        );
    }

    [Fact]
    public void PredeclaredIdOnAStandardModuleIsNotApplicableWhileADescriptionIs()
    {
        var drift = AttributeDrift.Between(Code, AttributeAnnotations.Read(Code), null, "standard", "Macros");

        Assert.Equal(DriftKind.AnnotationNotApplicable, drift[0].Kind);
        Assert.Contains("only applies to class modules", drift[0].Message);
        Assert.Equal(DriftKind.AnnotationNotApplied, drift[1].Kind);
    }

    [Fact]
    public void ParserProblemsRideAlong()
    {
        var code = Lines("Public Sub Go()", "End Sub", "'@PredeclaredId");
        var drift = AttributeDrift.Between(
            code,
            AttributeAnnotations.Read(code),
            Actual(false, null, null),
            "class",
            "Bag"
        );

        var one = Assert.Single(drift);
        Assert.Equal(DriftKind.AnnotationProblem, one.Kind);
        Assert.Equal("annotation-problem", one.Code);
        Assert.Equal(3, one.Line);
    }

    [Fact]
    public void EnumeratorAttributeParsesAndComparesUnderUnicodeMinusLocale()
    {
        var previous = CultureInfo.CurrentCulture;

        try
        {
            var unicodeMinus = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            unicodeMinus.NumberFormat.NegativeSign = "\u2212";
            CultureInfo.CurrentCulture = unicodeMinus;

            var code = Lines("'@Enumerator", "Public Function NewEnum() As IUnknown", "End Function");
            var actual = ModuleAttributes.Read(
                Lines(
                    "Attribute VB_Name = \"Bag\"",
                    "Public Function NewEnum() As IUnknown",
                    "Attribute NewEnum.VB_UserMemId = -4",
                    "End Function"
                )
            );

            Assert.Equal(-4, actual.Member("NewEnum").UserMemId);
            Assert.Empty(AttributeDrift.Between(code, AttributeAnnotations.Read(code), actual, "class", "Bag"));
        }

        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    [Fact]
    public void ModuleLevelAttributeDriftReportsEvenWhenMemberAndVariableTablesAreEmpty()
    {
        var plainCode = Lines("Option Explicit", "Public Sub Go()", "End Sub");
        var actual = Actual(
            predeclared: true,
            itemDescription: null,
            newEnumId: null,
            moduleDescription: "Hidden desc"
        );

        var drift = AttributeDrift.Between(plainCode, AttributeAnnotations.Read(plainCode), actual, "class", "Bag");
        Assert.Equal(2, drift.Count);
        Assert.Contains(
            drift,
            item => item.Kind == DriftKind.AttributeNotAnnotated && item.Annotation == AnnotationKind.ModuleDescription
        );
        Assert.Contains(
            drift,
            item => item.Kind == DriftKind.AttributeNotAnnotated && item.Annotation == AnnotationKind.PredeclaredId
        );
    }
}
