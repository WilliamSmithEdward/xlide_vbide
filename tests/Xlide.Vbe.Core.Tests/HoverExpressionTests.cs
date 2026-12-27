using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public class HoverExpressionTests
{
    [Fact]
    public void ExtractsSimpleIdentifier()
    {
        const string source = "Sub Demo()\r\n    Dim a As Long\r\n    a = 1\r\nEnd Sub";
        var offset = source.IndexOf("a = 1", StringComparison.Ordinal);

        var candidate = HoverExpression.ExtractCandidate(source, offset);

        Assert.NotNull(candidate);
        Assert.Equal("a", candidate.Value.Expression);
    }

    [Fact]
    public void ExtractsDottedMemberChain()
    {
        const string source = "Sub Demo()\r\n    Debug.Print ws.Name\r\nEnd Sub";
        var offset = source.IndexOf("Name", StringComparison.Ordinal) + 1;

        var candidate = HoverExpression.ExtractCandidate(source, offset);

        Assert.NotNull(candidate);
        Assert.Equal("ws.Name", candidate.Value.Expression);
    }

    [Fact]
    public void RejectsFunctionCallWithParentheses()
    {
        const string source = "Sub Demo()\r\n    x = ComputeTotal(a)\r\nEnd Sub";
        var offset = source.IndexOf("ComputeTotal", StringComparison.Ordinal) + 2;

        Assert.Null(HoverExpression.ExtractCandidate(source, offset));
    }

    [Fact]
    public void RejectsWithBlockLeadingDot()
    {
        const string source = "With ws\r\n    x = .Name\r\nEnd With";
        var offset = source.IndexOf("Name", StringComparison.Ordinal) + 1;

        Assert.Null(HoverExpression.ExtractCandidate(source, offset));
    }

    [Fact]
    public void RejectsKeywordsStringsAndComments()
    {
        const string source = "Dim x As Long ' comment a\r\nDim s As String: s = \"hello\"";

        Assert.Null(HoverExpression.ExtractCandidate(source, source.IndexOf("Dim", StringComparison.Ordinal)));
        Assert.Null(HoverExpression.ExtractCandidate(source, source.IndexOf("Long", StringComparison.Ordinal)));
        Assert.Null(HoverExpression.ExtractCandidate(source, source.IndexOf("comment", StringComparison.Ordinal)));
        Assert.Null(HoverExpression.ExtractCandidate(source, source.IndexOf("hello", StringComparison.Ordinal)));
    }

    [Fact]
    public void SafetyGuardBlocksCallableSignaturesAndAllowsVariables()
    {
        Assert.True(HoverExpression.IsSafeToEvaluate("a", "a As Long", ["Local variable in Demo"]));
        Assert.True(HoverExpression.IsSafeToEvaluate("ws.Name", "Property Get Name As String", null));
        Assert.True(HoverExpression.IsSafeToEvaluate("a", null, null));

        Assert.False(HoverExpression.IsSafeToEvaluate("RunJob", "Public Sub RunJob()", null));
        Assert.False(HoverExpression.IsSafeToEvaluate("Calc", "Private Function Calc() As Long", null));
        Assert.False(HoverExpression.IsSafeToEvaluate("Item", "Property Let Item(v As Variant)", null));
        Assert.False(HoverExpression.IsSafeToEvaluate("conn.Open", "Method Open(ConnectionString)", null));
        Assert.False(HoverExpression.IsSafeToEvaluate("conn.CustomAction", null, ["Method CustomAction"]));
        Assert.False(HoverExpression.IsSafeToEvaluate("objconnection.Open", null, null));
        Assert.False(HoverExpression.IsSafeToEvaluate("rs.Close", null, null));
        Assert.False(HoverExpression.IsSafeToEvaluate("rs.MoveNext", null, null));
        Assert.False(HoverExpression.IsSafeToEvaluate("wb.Save", null, null));
        Assert.False(HoverExpression.IsSafeToEvaluate("rng.ClearContents", null, null));
        Assert.True(HoverExpression.IsSafeToEvaluate("rs.State", null, null));
        Assert.True(HoverExpression.IsSafeToEvaluate("rs.EOF", null, null));
        Assert.True(HoverExpression.IsSafeToEvaluate("Source.RecordCount", null, null));
    }

    [Fact]
    public void RejectsStatementPositionParenthesisLessMethodAndSubCalls()
    {
        const string source = "Sub Demo()\r\n"
            + "    objconnection.Open\r\n"
            + "    objconnection.Open connStr\r\n"
            + "    Call objconnection.Open\r\n"
            + "    CustomObj.DoSideEffect\r\n"
            + "    CustomObj.DoSideEffect arg1, arg2\r\n"
            + "    If ready Then CustomObj.DoSideEffect Else CustomObj.OtherAction\r\n"
            + "    x = 1: CustomObj.DoSideEffect\r\n"
            + "    100 CustomObj.DoSideEffect\r\n"
            + "    DoWork\r\n"
            + "    MyLabel:\r\n"
            + "    x = a + _\r\n"
            + "        b\r\n"
            + "    ws.Name = \"Sheet1\"\r\n"
            + "End Sub";

        // Bare and argument-carrying statement calls are rejected.
        Assert.Null(
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("objconnection.Open\r\n", StringComparison.Ordinal) + 15
            )
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(source, source.IndexOf("Open connStr", StringComparison.Ordinal) + 1)
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("Call objconnection.Open", StringComparison.Ordinal) + 20
            )
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(source, source.IndexOf("DoSideEffect\r\n", StringComparison.Ordinal) + 2)
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(source, source.IndexOf("DoSideEffect arg1", StringComparison.Ordinal) + 2)
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("Then CustomObj.DoSideEffect", StringComparison.Ordinal) + 18
            )
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("Else CustomObj.OtherAction", StringComparison.Ordinal) + 18
            )
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf(": CustomObj.DoSideEffect", StringComparison.Ordinal) + 14
            )
        );
        Assert.Null(
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("100 CustomObj.DoSideEffect", StringComparison.Ordinal) + 16
            )
        );
        Assert.Null(HoverExpression.ExtractCandidate(source, source.IndexOf("DoWork", StringComparison.Ordinal) + 2));
        Assert.Null(HoverExpression.ExtractCandidate(source, source.IndexOf("MyLabel:", StringComparison.Ordinal) + 2));

        // Arguments, receivers before '.', continuation lines, and assignment targets still extract.
        Assert.Equal(
            "connStr",
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("connStr", StringComparison.Ordinal) + 2
            )?.Expression
        );
        Assert.Equal(
            "arg1",
            HoverExpression.ExtractCandidate(source, source.IndexOf("arg1", StringComparison.Ordinal) + 1)?.Expression
        );
        Assert.Equal(
            "objconnection",
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("objconnection.Open\r\n", StringComparison.Ordinal) + 3
            )?.Expression
        );
        Assert.Equal(
            "b",
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("        b\r\n", StringComparison.Ordinal) + 8
            )?.Expression
        );
        Assert.Equal(
            "ws.Name",
            HoverExpression.ExtractCandidate(
                source,
                source.IndexOf("ws.Name", StringComparison.Ordinal) + 4
            )?.Expression
        );
    }

    [Fact]
    public void FormatLiveValueCleansOutputAndRejectsErrors()
    {
        Assert.Equal("1", HoverExpression.FormatLiveValue(" 1 \r\n"));
        Assert.Equal("Sheet1", HoverExpression.FormatLiveValue("Sheet1\r\n"));
        Assert.Null(HoverExpression.FormatLiveValue(""));
        Assert.Null(
            HoverExpression.FormatLiveValue("Run-time error '91': Object variable or With block variable not set")
        );
        Assert.Null(HoverExpression.FormatLiveValue("Compile error: Syntax error"));
    }
}
