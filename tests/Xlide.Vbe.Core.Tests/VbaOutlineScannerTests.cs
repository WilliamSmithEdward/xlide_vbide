using Xlide.Vbe.Core.Vba;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class VbaOutlineScannerTests
{
    [Fact]
    public void ScansReconcileStyleModuleWithBareEndAndColonStatements()
    {
        var source = string.Join("\r\n", [
            "Option Explicit",
            "Private rsp",
            "Public reconcileFlag",
            "Public SearchVersion As String",
            "Public objConnection As Object",
            "",
            "Sub DoesStatementExist()",
            "    Dim lastrow As Long",
            "    lastrow = 0: lastrow = 10",
            "    If lastrow = 0 Then",
            "        If True Then",
            "            End",
            "        End If",
            "    End If",
            "    rsp = vbYes",
            "End Sub",
            "",
            "Private Sub HelperStep()",
            "    Const LOCAL_ONLY As Long = 5",
            "    Dim x As Long",
            "End Sub",
            "",
            "Public Function ComputeDelta(ByVal a As Long) As Long",
            "    ComputeDelta = a",
            "End Function"
        ]);

        var items = VbaOutlineScanner.Scan(source);

        Assert.Collection(
            items,
            item =>
            {
                Assert.Equal("DoesStatementExist", item.Name);
                Assert.Equal("Sub", item.Kind);
                Assert.Equal("Public", item.Visibility);
                Assert.Equal(7, item.Line);
                Assert.Equal(16, item.EndLine);
            },
            item =>
            {
                Assert.Equal("HelperStep", item.Name);
                Assert.Equal("Sub", item.Kind);
                Assert.Equal("Private", item.Visibility);
                Assert.Equal(18, item.Line);
                Assert.Equal(21, item.EndLine);
            },
            item =>
            {
                Assert.Equal("ComputeDelta", item.Name);
                Assert.Equal("Function", item.Kind);
                Assert.Equal("Public", item.Visibility);
                Assert.Equal(23, item.Line);
                Assert.Equal(25, item.EndLine);
            }
        );
    }

    [Fact]
    public void ScansPropertiesEnumsTypesModuleConstsAndContinuations()
    {
        var source = string.Join("\n", [
            "Option Explicit",
            "Const IMPLICIT_PRIV = 1, SECOND_PRIV As String = \"a,b\"",
            "Public Const MAX_ITEMS As Long = 10",
            "Private Enum Status",
            "    Ready = 0",
            "End Enum",
            "Type Record",
            "    Id As Long",
            "End Type",
            "#If VBA7 Then",
            "Friend Static Function _",
            "    NextId() As Long",
            "    NextId = 1",
            "End Function",
            "#End If",
            "Public Property Get Value() As Long: Value = 1: End Property",
            "Public Property Let Value(ByVal v As Long)",
            "End Property",
            "Public Property Set Target(ByVal obj As Object)",
            "End Property",
            "Public Sub 日本語処理()",
            "End Sub"
        ]);

        var items = VbaOutlineScanner.Scan(source);

        Assert.Equal(
            [
                ("IMPLICIT_PRIV", "Const", "Private", 2),
                ("SECOND_PRIV", "Const", "Private", 2),
                ("MAX_ITEMS", "Const", "Public", 3),
                ("Status", "Enum", "Private", 4),
                ("Record", "Type", "Public", 7),
                ("NextId", "Function", "Friend", 11),
                ("Value", "Property Get", "Public", 16),
                ("Value", "Property Let", "Public", 17),
                ("Target", "Property Set", "Public", 19),
                ("日本語処理", "Sub", "Public", 21)
            ],
            [.. items.Select(i => (i.Name, i.Kind, i.Visibility, i.Line))]
        );
    }

    [Fact]
    public void RecoversCleanlyFromUnclosedProceduresAndStringsContainingEndSub()
    {
        var source = string.Join("\n", [
            "Sub WithString()",
            "    Dim s As String: s = \"End Sub\"",
            "    Const IGNORED_LOCAL = 1",
            "End Sub",
            "Sub UnclosedProc()",
            "    If True Then",
            "Function AfterUnclosed() As Long",
            "    AfterUnclosed = 42",
            "End Function"
        ]);

        var items = VbaOutlineScanner.Scan(source);

        Assert.Collection(
            items,
            item =>
            {
                Assert.Equal("WithString", item.Name);
                Assert.Equal(1, item.Line);
                Assert.Equal(4, item.EndLine);
            },
            item =>
            {
                Assert.Equal("UnclosedProc", item.Name);
                Assert.Equal(5, item.Line);
                Assert.Equal(6, item.EndLine);
            },
            item =>
            {
                Assert.Equal("AfterUnclosed", item.Name);
                Assert.Equal(7, item.Line);
                Assert.Equal(9, item.EndLine);
            }
        );
    }
}
