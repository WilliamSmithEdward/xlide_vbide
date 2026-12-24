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
