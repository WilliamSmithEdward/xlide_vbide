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

    [Fact]
    public void BreakHoverBlocksUncommittedDeferredLocalsAndCrossProcedureLocals()
    {
        const string baseline = """
            Option Explicit

            Public Sub RunDemo()
                Dim result As Long
                result = ComputeSubtotal(100)
                Debug.Print result
            End Sub

            Public Function ComputeSubtotal(ByVal baseVal As Long) As Long
                Dim subtotal As Long
                subtotal = baseVal + 20
                Stop
                subtotal = subtotal + 10
                ComputeSubtotal = subtotal
            End Function
            """;

        const string edited = """
            Option Explicit

            Public Sub RunDemo()
                Dim result As Long
                result = ComputeSubtotal(100)
                Debug.Print result
            End Sub

            Public Function ComputeSubtotal(ByVal baseVal As Long) As Long
                Dim subtotal As Long
                subtotal = baseVal + 20
                Dim bonus As Long
                bonus = 5
                'Stop
                subtotal = subtotal * 2 + bonus
                ComputeSubtotal = subtotal
            End Function
            """;

        var bonusOffset = edited.IndexOf("bonus = 5", StringComparison.Ordinal);

        // Uncommitted deferred local `bonus` (and `bonus.Anything`) must NEVER hit VBE7's Immediate window.
        Assert.False(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "bonus",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Dim bonus As Long",
                staticDetails: ["Local variable in ComputeSubtotal"],
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false
            )
        );
        Assert.False(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "bonus.Value",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Property Value As Variant",
                staticDetails: null,
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false
            )
        );

        // Hovering `result` inside `RunDemo` while paused in `ComputeSubtotal` must NOT evaluate in `ComputeSubtotal`.
        var resultOffset = edited.IndexOf("result = ComputeSubtotal", StringComparison.Ordinal);
        Assert.False(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "result",
                edited,
                resultOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Dim result As Long",
                staticDetails: ["Local variable in RunDemo"],
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false
            )
        );

        // Undeclared typo while paused must NOT evaluate in VBE7's Immediate window.
        Assert.False(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "subtotl",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: null,
                staticDetails: null,
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false
            )
        );

        // Deferred module-level symbol in another pending module must also be blocked until committed.
        const string otherBase = "Option Explicit\r\nPublic gExisting As Long";
        const string otherEdited = "Option Explicit\r\nPublic gExisting As Long\r\nPublic gDeferred As Long";
        Assert.False(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "gDeferred",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Public gDeferred As Long",
                staticDetails: ["Module variable in Module2"],
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false,
                otherPendingModules: [(otherEdited, otherBase)]
            )
        );

        // Bound native local member chain (`ws.Name`), `Me.Caption`, existing module variable, and typelib globals
        // remain allowed.
        Assert.True(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "ws.Name",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Property Name As String",
                staticDetails: ["Excel.Worksheet"],
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: true
            )
        );
        Assert.True(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "Me.Caption",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: null,
                staticDetails: null,
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false
            )
        );
        Assert.True(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "gExisting",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Public gExisting As Long",
                staticDetails: ["Module variable in Module2"],
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false,
                otherPendingModules: [(otherEdited, otherBase)]
            )
        );
        Assert.True(
            HoverExpression.CanEvaluateBreakHoverInImmediate(
                "ActiveSheet.Name",
                edited,
                bonusOffset,
                baseline,
                pausedProcedure: "ComputeSubtotal",
                hasStaticAnalysis: true,
                staticSignature: "Property ActiveSheet As Object",
                staticDetails: ["Excel._Global"],
                hasLocalsSnapshot: true,
                isBoundInNativeLocals: false
            )
        );
    }

    [Fact]
    public void ImmediateLineGuardFindsDeferredOnlyDeclarationsInResetRequiredModules()
    {
        const string baseline = """
            Option Explicit
            Public Function ComputeSubtotal(ByVal baseVal As Long) As Long
                Dim subtotal As Long
                subtotal = baseVal + 20
                Stop
                ComputeSubtotal = subtotal
            End Function
            """;

        const string editedWithResetAndNewLocal = """
            Option Explicit
            Public gNewGlobal As Long
            Public Function ComputeSubtotal(ByVal baseVal As Long) As Long
                Dim subtotal As Long
                subtotal = baseVal + 20
                Dim bonus As Long
                bonus = 5
                Stop
                ComputeSubtotal = subtotal
            End Function
            """;

        var unapplied = new[] { ("Module1", editedWithResetAndNewLocal, (string?)baseline) };
        var boundLocals = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "baseVal", "subtotal", "ComputeSubtotal"
        };

        var hitLocal = HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
            "? bonus + 1",
            pausedModule: "Module1",
            pausedProcedure: "ComputeSubtotal",
            unapplied,
            boundLocals
        );
        Assert.Equal(("bonus", "Module1"), hitLocal);

        var hitGlobal = HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
            "? gNewGlobal",
            pausedModule: "Module1",
            pausedProcedure: "ComputeSubtotal",
            unapplied,
            boundLocals
        );
        Assert.Equal(("gNewGlobal", "Module1"), hitGlobal);

        // Existing locals, member access `.bonus`, named arguments `bonus:=1`, and strings/comments are allowed.
        Assert.Null(
            HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
                "subtotal = 500",
                pausedModule: "Module1",
                pausedProcedure: "ComputeSubtotal",
                unapplied,
                boundLocals
            )
        );
        Assert.Null(
            HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
                "? obj.bonus",
                pausedModule: "Module1",
                pausedProcedure: "ComputeSubtotal",
                unapplied,
                boundLocals
            )
        );
        Assert.Null(
            HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
                "? \"bonus\" ' bonus",
                pausedModule: "Module1",
                pausedProcedure: "ComputeSubtotal",
                unapplied,
                boundLocals
            )
        );
    }

    [Fact]
    public void FirstDeferredOnlyIdentifierInImmediateLineIsolatesIdenticalModuleNamesAcrossProjects()
    {
        const string baseline = "Option Explicit\r\n"
            + "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long\r\n"
            + "    Dim subtotal As Long\r\n"
            + "    subtotal = baseVal + 20\r\n"
            + "    Stop\r\n"
            + "    ComputeSubtotal = subtotal\r\n"
            + "End Function";

        const string editedInOtherBook = "Option Explicit\r\n"
            + "Public gOtherGlobal As Long\r\n"
            + "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long\r\n"
            + "    Dim subtotal As Long\r\n"
            + "    Dim bonusInPersonal As Long\r\n"
            + "    subtotal = baseVal + 20\r\n"
            + "    Stop\r\n"
            + "    ComputeSubtotal = subtotal\r\n"
            + "End Function";

        const string editedInPausedBook = "Option Explicit\r\n"
            + "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long\r\n"
            + "    Dim subtotal As Long\r\n"
            + "    Dim bonusInActive As Long\r\n"
            + "    subtotal = baseVal + 20\r\n"
            + "    Stop\r\n"
            + "    ComputeSubtotal = subtotal\r\n"
            + "End Function";

        var unapplied = new (string Module, string? Project, string Edited, string? Baseline)[]
        {
            ("Module1", "PERSONAL.XLSB", editedInOtherBook, baseline),
            ("Module1", "break_test.xlsm", editedInPausedBook, baseline)
        };
        var boundLocals = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "baseVal", "subtotal", "ComputeSubtotal"
        };

        // Deferred symbol in PERSONAL.XLSB's Module1 must NOT block Immediate/Locals in break_test.xlsm's Module1.
        Assert.Null(
            HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
                "subtotal = bonusInPersonal + 10",
                pausedModule: "Module1",
                pausedProject: "break_test.xlsm",
                pausedProcedure: "ComputeSubtotal",
                unapplied,
                boundLocals
            )
        );
        Assert.Null(
            HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
                "? gOtherGlobal",
                pausedModule: "Module1",
                pausedProject: "break_test.xlsm",
                pausedProcedure: "ComputeSubtotal",
                unapplied,
                boundLocals
            )
        );

        // Deferred symbol in break_test.xlsm's own Module1 IS caught (including inside Locals `subtotal = bonusInActive
        // + 500`).
        var hit = HoverExpression.FirstDeferredOnlyIdentifierInImmediateLine(
            "subtotal = bonusInActive + 500",
            pausedModule: "Module1",
            pausedProject: "break_test.xlsm",
            pausedProcedure: "ComputeSubtotal",
            unapplied,
            boundLocals
        );
        Assert.Equal(("bonusInActive", "Module1"), hit);
    }

    [Fact]
    public void ExtractsLiteralArraySubscriptsOnlyWhenOptedIn()
    {
        const string source = "Sub test999()\r\n"
            + "    Debug.Print myarray(0, 0), myarray(0, 1)\r\n"
            + "    x = pts(1).X\r\n"
            + "    y = ComputeTotal(a)\r\n"
            + "    z = GetEmpty()\r\n"
            + "End Sub";

        var onArrName = source.IndexOf("myarray(0, 0)", StringComparison.Ordinal) + 2;
        var insideSubscript = source.IndexOf("(0, 1)", StringComparison.Ordinal) + 4;
        var onUdtField = source.IndexOf(".X", StringComparison.Ordinal) + 1;
        var onVarCall = source.IndexOf("ComputeTotal(a)", StringComparison.Ordinal) + 3;
        var onZeroArgCall = source.IndexOf("GetEmpty()", StringComparison.Ordinal) + 2;

        // Default (allowLiteralSubscripts: false) still rejects any parenthesized invocation.
        Assert.Null(HoverExpression.ExtractCandidate(source, onArrName));

        // Opt-in extracts integer-literal array subscripts whether hovered on name or subscript digits.
        var cand0 = HoverExpression.ExtractCandidate(source, onArrName, allowLiteralSubscripts: true);
        Assert.NotNull(cand0);
        Assert.Equal("myarray(0, 0)", cand0.Value.Expression);
        Assert.Equal("myarray", HoverExpression.RootIdentifier(cand0.Value.Expression));
        Assert.True(
            HoverExpression.IsSafeToEvaluate(
                cand0.Value.Expression,
                "Dim myarray() As Variant",
                ["Local variable in test999"],
                allowLiteralSubscripts: true
            )
        );

        var cand1 = HoverExpression.ExtractCandidate(source, insideSubscript, allowLiteralSubscripts: true);
        Assert.NotNull(cand1);
        Assert.Equal("myarray(0, 1)", cand1.Value.Expression);

        var candField = HoverExpression.ExtractCandidate(source, onUdtField, allowLiteralSubscripts: true);
        Assert.NotNull(candField);
        Assert.Equal("pts(1).X", candField.Value.Expression);
        Assert.Equal("pts", HoverExpression.RootIdentifier(candField.Value.Expression));

        // Non-literal arguments, empty parentheses, and callable signatures remain blocked even when opted in.
        Assert.Null(HoverExpression.ExtractCandidate(source, onVarCall, allowLiteralSubscripts: true));
        Assert.Null(HoverExpression.ExtractCandidate(source, onZeroArgCall, allowLiteralSubscripts: true));
        Assert.False(
            HoverExpression.IsSafeToEvaluate(
                "ComputeTotal(0)",
                "Private Function ComputeTotal(n As Long) As Long",
                null,
                allowLiteralSubscripts: true
            )
        );

        Assert.True(HoverExpression.IsAllocatedArrayDebuggerType("Variant/Variant(0 to 0, 0 to 1)"));
        Assert.True(HoverExpression.IsAllocatedArrayDebuggerType("Long(1 to 10)"));
        Assert.False(HoverExpression.IsAllocatedArrayDebuggerType("Variant()"));
        Assert.False(HoverExpression.IsAllocatedArrayDebuggerType("Collection/Collection"));
        Assert.False(HoverExpression.IsAllocatedArrayDebuggerType("Long"));
    }

    [Fact]
    public void LocalsContextMatchesFrameDetectsCrossFrameSnapshots()
    {
        Assert.True(
            HoverExpression.LocalsContextMatchesFrame(
                "Bank_7_1.xlsm.ReadSQLData.CallerChain636",
                "ReadSQLData",
                "CallerChain636"
            )
        );
        Assert.False(
            HoverExpression.LocalsContextMatchesFrame(
                "Bank_7_1.xlsm.ReadSQLData.CalleeWithClass636",
                "ReadSQLData",
                "CallerChain636"
            )
        );
        Assert.False(
            HoverExpression.LocalsContextMatchesFrame(
                "Bank_7_1.xlsm.OtherMod.CallerChain636",
                "ReadSQLData",
                "CallerChain636"
            )
        );
        Assert.True(HoverExpression.LocalsContextMatchesFrame(null, "ReadSQLData", "CallerChain636"));
        Assert.True(HoverExpression.LocalsContextMatchesFrame("ReadSQLData", "ReadSQLData", "CallerChain636"));
    }

    [Fact]
    public void WatchContextMatchesFrameHandlesWildcardsSingleSegmentAndMismatches()
    {
        Assert.True(
            HoverExpression.WatchContextMatchesFrame(
                "Bank_7_1.xlsm.ReadSQLData.CallerChain636",
                "ReadSQLData",
                "CallerChain636"
            )
        );
        Assert.False(
            HoverExpression.WatchContextMatchesFrame(
                "Bank_7_1.xlsm.ReadSQLData.OtherProc",
                "ReadSQLData",
                "CallerChain636"
            )
        );
        Assert.False(
            HoverExpression.WatchContextMatchesFrame(
                "Bank_7_1.xlsm.OtherMod.CallerChain636",
                "ReadSQLData",
                "CallerChain636"
            )
        );
        Assert.True(
            HoverExpression.WatchContextMatchesFrame("ReadSQLData.(All Procedures)", "ReadSQLData", "CallerChain636")
        );
        Assert.True(
            HoverExpression.WatchContextMatchesFrame("ReadSQLData.（すべてのプロシージャ）", "ReadSQLData", "CallerChain636")
        );
        Assert.True(
            HoverExpression.WatchContextMatchesFrame("(All Modules).(All Procedures)", "ReadSQLData", "CallerChain636")
        );
        Assert.True(HoverExpression.WatchContextMatchesFrame("ReadSQLData", "ReadSQLData", "CallerChain636"));
        Assert.False(HoverExpression.WatchContextMatchesFrame("OtherMod", "ReadSQLData", "CallerChain636"));
        Assert.True(HoverExpression.WatchContextMatchesFrame("(All Modules)", "ReadSQLData", "CallerChain636"));
    }
}
