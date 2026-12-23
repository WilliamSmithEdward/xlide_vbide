using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class ProcedureTextExtractorTests
{
    [Fact]
    public void ExtractsSubWithLeadingComments()
    {
        const string source = """
            Option Explicit

            ' Greeting helper
            ' Prints hello
            Public Sub SayHello(ByVal name As String)
                Debug.Print "Hello, " & name
            End Sub

            Private Function Add(a As Long, b As Long) As Long
                Add = a + b
            End Function
            """;

        var extracted = ProcedureTextExtractor.Extract(source, 5, "SayHello");
        Assert.Equal(
            "' Greeting helper\r\n' Prints hello\r\nPublic Sub SayHello(ByVal name As String)\r\n    Debug.Print \"Hello, \" & name\r\nEnd Sub",
            extracted
        );
    }

    [Fact]
    public void IgnoresEndSubInsideStringLiteralOrComment()
    {
        const string source = """
            Sub Tricky()
                Dim s As String
                s = "End Sub" ' End Sub
                Debug.Print s
            End Sub
            """;

        var extracted = ProcedureTextExtractor.Extract(source, 1, "Tricky");
        Assert.Equal(
            "Sub Tricky()\r\n    Dim s As String\r\n    s = \"End Sub\" ' End Sub\r\n    Debug.Print s\r\nEnd Sub",
            extracted
        );
    }

    [Fact]
    public void ExtractsSingleLineProcedureAndPropertyGet()
    {
        const string source = """
            Public Sub OneLiner(): Debug.Print 1: End Sub
            Public Property Get Title() As String
                Title = "XLIDE"
            End Property
            """;

        Assert.Equal(
            "Public Sub OneLiner(): Debug.Print 1: End Sub",
            ProcedureTextExtractor.Extract(source, 1, "OneLiner")
        );
        Assert.Equal(
            "Public Property Get Title() As String\r\n    Title = \"XLIDE\"\r\nEnd Property",
            ProcedureTextExtractor.Extract(source, 2, "Title")
        );
    }

    [Fact]
    public void FallsBackToMemberNameWhenLineShifted()
    {
        const string source = """
            Option Explicit

            Public Function Compute() As Long
                Compute = 42
            End Function
            """;

        var extracted = ProcedureTextExtractor.Extract(source, 1, "Compute");
        Assert.Equal("Public Function Compute() As Long\r\n    Compute = 42\r\nEnd Function", extracted);
    }
}
