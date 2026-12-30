using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class BreakModeEditPlanTests
{
    private const string SampleModule = """
        Option Explicit

        Public gResult As String

        Public Sub AboveSub()
            Dim a As Long
            a = 10
        End Sub

        Public Sub TargetSub(ByVal x As Long)
            Dim y As Long
            y = x + 1
            If y > 0 Then
                y = y + 10
            End If
            Stop
            y = y + 100
            gResult = "y=" & y
        End Sub
        """;

    [Fact]
    public void IdenticalOrLineEndingOnlyChangeReturnsNoChange()
    {
        var crlf = SampleModule
            .Replace("\r\n", "\n")
            .Replace("\n", "\r\n");
        var lf = SampleModule.Replace("\r\n", "\n");

        Assert.Equal(BreakModeEditKind.NoChange, BreakModeEditPlan.Plan(crlf, lf).Kind);
        Assert.Equal(BreakModeEditKind.NoChange, BreakModeEditPlan.Plan(lf, crlf).Kind);
    }

    [Fact]
    public void StatementAndControlFlowEditsInsideProceduresAreSafe()
    {
        var edited = SampleModule
            .Replace("a = 10", "a = 99")
            .Replace("y = x + 1", "y = x + 2")
            .Replace("If y > 0 Then", "If y > 1 Then")
            .Replace("Stop", "'Stop")
            .Replace("y = y + 100", "y = y + 500\r\n    For x = 1 To 3\r\n        y = y + x\r\n    Next x");

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
        Assert.NotEmpty(plan.Changes);
        Assert.DoesNotContain(plan.Changes, c => c.Removed.Contains("End Sub", StringComparison.Ordinal));
        Assert.DoesNotContain(plan.Changes, c => c.Removed.Contains("Dim y", StringComparison.Ordinal));
    }

    [Fact]
    public void InsertingNewLocalDimStaticOrConstInsideProcedureIsSafe()
    {
        var edited = SampleModule.Replace(
            "    y = y + 100",
            "    Dim z As Long\r\n    Static s As Long\r\n    Const K As Long = 5\r\n    y = y + 100"
        );

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
        Assert.Single(plan.Changes);
    }

    [Fact]
    public void InsertingLinesAboveStopIsSafe()
    {
        var edited = SampleModule.Replace(
            "    y = x + 1",
            "    ' comment above stop\r\n    y = x + 1\r\n    y = y + 3"
        );

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
    }

    [Fact]
    public void CommentInDeclarationsSectionIsSafe()
    {
        var edited = SampleModule.Replace("Option Explicit", "Option Explicit\r\n' harmless header comment");

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
    }

    [Fact]
    public void ModifyingExistingLocalDimRequiresReset()
    {
        var edited = SampleModule.Replace("Dim y As Long", "Dim y As Double");

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void DeletingExistingLocalDimRequiresReset()
    {
        var edited = SampleModule
            .Replace("    Dim y As Long\r\n", string.Empty)
            .Replace("    Dim y As Long\n", string.Empty);

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void AddingModuleLevelVariableRequiresReset()
    {
        var edited = SampleModule.Replace(
            "Public gResult As String",
            "Public gResult As String\r\nPublic gExtra As Long"
        );

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void AddingNewSubRequiresReset()
    {
        var edited = SampleModule + "\r\n\r\nPublic Sub BrandNew()\r\nEnd Sub";

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void RemovingProcedureRequiresReset()
    {
        var edited = SampleModule
            .Replace("Public Sub AboveSub()\r\n    Dim a As Long\r\n    a = 10\r\nEnd Sub\r\n", string.Empty)
            .Replace("Public Sub AboveSub()\n    Dim a As Long\n    a = 10\nEnd Sub\n", string.Empty);

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void ChangingProcedureSignatureRequiresReset()
    {
        var edited = SampleModule.Replace(
            "Public Sub TargetSub(ByVal x As Long)",
            "Public Sub TargetSub(ByVal x As Long, Optional ByVal k As Long = 0)"
        );

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void ModifyingContinuationLineOfProcedureSignatureRequiresReset()
    {
        const string continued = """
            Option Explicit

            Public Sub Multi( _
                ByVal a As Long, _
                ByVal b As Long)
                Debug.Print a + b
            End Sub
            """;

        var edited = continued.Replace("ByVal b As Long)", "ByVal b As Double)");

        var plan = BreakModeEditPlan.Plan(continued, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Theory]
    [InlineData("    With ActiveSheet\r\n        .Name = \"A\"\r\n    End With")]
    [InlineData("    Select Case y\r\n    Case 1\r\n        y = 2\r\n    End Select")]
    [InlineData("    #If VBA7 Then\r\n        y = 2\r\n    #End If")]
    public void VbeResetOnlyBlockStatementsRequireReset(string snippet)
    {
        var edited = SampleModule.Replace("    y = y + 100", snippet + "\r\n    y = y + 100");

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
    }

    [Fact]
    public void KeywordsInsideStringLiteralsOrCommentsDoNotFoolScanner()
    {
        var edited = SampleModule.Replace(
            "gResult = \"y=\" & y",
            "gResult = \"End Sub Dim x With Select Case\" ' Public Sub Fake()"
        );

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
    }

    [Fact]
    public void MapLineTracksInsertionsAndDeletionsAboveStop()
    {
        // Stop is on line 16 of SampleModule.
        var lines = SampleModule
            .Replace("\r\n", "\n")
            .Split('\n');
        var stopLine = Array.FindIndex(lines, l => l.Trim() == "Stop") + 1;
        Assert.True(stopLine > 10);

        var insertedAbove = SampleModule.Replace(
            "    y = x + 1",
            "    ' line 1\r\n    ' line 2\r\n    ' line 3\r\n    y = x + 1"
        );
        Assert.Equal(stopLine + 3, BreakModeEditPlan.MapLine(SampleModule, insertedAbove, stopLine));

        var insertedBelow = SampleModule.Replace("    y = y + 100", "    y = y + 50\r\n    y = y + 100");
        Assert.Equal(stopLine, BreakModeEditPlan.MapLine(SampleModule, insertedBelow, stopLine));

        var deletedAbove = SampleModule
            .Replace("    If y > 0 Then\r\n        y = y + 10\r\n    End If\r\n", string.Empty)
            .Replace("    If y > 0 Then\n        y = y + 10\n    End If\n", string.Empty);
        Assert.Equal(stopLine - 3, BreakModeEditPlan.MapLine(SampleModule, deletedAbove, stopLine));

        // Undoing back to baseline restores the exact stop line.
        Assert.Equal(stopLine, BreakModeEditPlan.MapLine(SampleModule, SampleModule, stopLine));

        // Replacing Stop + next statement with `Dim bonus As Long` + `bonus = 5` + `'Stop` + `subtotal = subtotal * 2`
        // anchors the yellow stop arrow on `bonus = 5` (first executable statement in the replacement window)
        // rather than on the non-executable `Dim bonus As Long` declaration.
        const string computeBase = "Option Explicit\r\n\r\n"
            + "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long\r\n"
            + "    Dim subtotal As Long\r\n"
            + "    subtotal = baseVal + 20\r\n"
            + "    Stop\r\n"
            + "    subtotal = subtotal + 10\r\n"
            + "    ComputeSubtotal = subtotal\r\n"
            + "End Function";
        const string computeEdited = "Option Explicit\r\n\r\n"
            + "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long\r\n"
            + "    Dim subtotal As Long\r\n"
            + "    subtotal = baseVal + 20\r\n"
            + "    Dim bonus As Long\r\n"
            + "    bonus = 5\r\n"
            + "    'Stop\r\n"
            + "    subtotal = subtotal * 2\r\n"
            + "    ComputeSubtotal = subtotal\r\n"
            + "End Function";
        Assert.Equal(7, BreakModeEditPlan.MapLine(computeBase, computeEdited, 6));

        // Single-line `Dim bonus As Long: bonus = 5` carries an executable sub-statement on line 6 itself.
        var computeColon = computeEdited.Replace(
            "    Dim bonus As Long\r\n    bonus = 5",
            "    Dim bonus As Long: bonus = 5"
        );
        Assert.Equal(6, BreakModeEditPlan.MapLine(computeBase, computeColon, 6));
    }

    [Fact]
    public void BreakStopTrackerAdjustsTrueStopLineWhenMatchingModule()
    {
        var tracker = new BreakStopTracker();
        var initial = new BreakLocation("proj1", "ModA", 24);
        tracker.OnBreakPoll(initial, nowMs: 1000, inNativeVbeMode: false, observedProcedure: "TargetSub");
        Assert.Equal(24, tracker.TrueStop?.Line);

        // Unrelated module does not move TrueStop.
        tracker.AdjustTrueStopLine("proj1", "ModB", 10);
        Assert.Equal(24, tracker.TrueStop?.Line);

        // Matching module shifts TrueStop and LastObservedPane together.
        tracker.AdjustTrueStopLine("proj1", "ModA", 27);
        Assert.Equal(27, tracker.TrueStop?.Line);
        Assert.Equal(27, tracker.LastObservedPane?.Line);
    }

    [Fact]
    public void HasSharedLineLabelDetectsDuplicateLabelsWhileIgnoringKeywordsAndStrings()
    {
        Assert.True(BreakModeEditPlan.HasSharedLineLabel("MyLabel: y = 1", "mylabel: y = 2"));
        Assert.True(BreakModeEditPlan.HasSharedLineLabel("100 y = 1", "100 y = 2"));
        Assert.False(BreakModeEditPlan.HasSharedLineLabel("LabelA: y = 1", "LabelB: y = 2"));
        Assert.False(BreakModeEditPlan.HasSharedLineLabel("Else: y = 1", "Else: y = 2"));
        Assert.False(BreakModeEditPlan.HasSharedLineLabel("    ' FakeLabel: y = 1", "    ' FakeLabel: y = 2"));
        Assert.False(BreakModeEditPlan.HasSharedLineLabel("    s = \"FakeLabel:\"", "    s = \"FakeLabel:\""));
    }

    [Fact]
    public void ForEachArraysNewObjectsGoSubAndOnErrorResumeAreSafe()
    {
        var edited = SampleModule.Replace(
            "    y = y + 100",
            string.Join(
                "\r\n",
                "    Dim v As Variant",
                "    Dim arr(1 To 3) As Long",
                "    Dim dyn() As Long",
                "    Dim col As New Collection",
                "    Dim fs As String * 5",
                "    ReDim dyn(1 To 2)",
                "    For Each v In Array(1, 2)",
                "        y = y + CLng(v)",
                "    Next v",
                "    On Error GoTo Handler",
                "    GoSub HelperLabel",
                "    y = y + 100",
                "    Exit Sub",
                "HelperLabel:",
                "    y = y + 1",
                "    Return",
                "Handler:",
                "    Resume Next"
            )
        );

        var plan = BreakModeEditPlan.Plan(SampleModule, edited);

        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
    }

    [Fact]
    public void AnyLineContinuationEditOrInsertionRequiresReset()
    {
        // Adding a line-continued arithmetic expression inside a procedure triggers VBE7 reset.
        var insertedCont = SampleModule.Replace("    y = y + 100", "    y = y + _\r\n        100");
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, insertedCont).Kind);

        // Editing the second line of an existing continued expression also triggers VBE7 reset.
        var modifiedCont = insertedCont.Replace("        100", "        200");
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(insertedCont, modifiedCont).Kind);

        // Empirically verified in VBE7 (#607): a trailing ` _` on a comment line IS a real physical
        // line continuation in VBA (it continues the comment onto the next line and prompts Reset).
        var commentContinuation = SampleModule.Replace(
            "    y = y + 100",
            "    ' trailing comment _\r\n    y = y + 100"
        );
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, commentContinuation).Kind);

        // Underscore inside a closed string literal (`"trailing _"`) is NOT at the end of the line and stays Safe.
        var stringUnderscore = SampleModule.Replace(
            "    y = y + 100",
            "    gResult = \"trailing _\"\r\n    y = y + 100"
        );
        Assert.Equal(BreakModeEditKind.Safe, BreakModeEditPlan.Plan(SampleModule, stringUnderscore).Kind);
    }

    [Fact]
    public void ColonAndLabeledDeclarationsAndResetOnlyBlocksAreClassifiedAccurately()
    {
        // Modifying a labeled Dim (`Lbl: Dim y As Long`) requires Reset.
        var withLabeledDim = SampleModule.Replace("    Dim y As Long", "LblDim: Dim y As Long");
        var modLabeledDim = withLabeledDim.Replace("LblDim: Dim y As Long", "LblDim: Dim y As Double");
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(withLabeledDim, modLabeledDim).Kind);

        // Modifying a colon-separated Dim (`x = 1: Dim z As Long`) requires Reset, while adding a new one is Safe.
        var addedColonDim = SampleModule.Replace("    y = y + 100", "    y = 1: Dim z As Long: y = y + z");
        Assert.Equal(BreakModeEditKind.Safe, BreakModeEditPlan.Plan(SampleModule, addedColonDim).Kind);
        var modColonDim = addedColonDim.Replace("Dim z As Long", "Dim z As Double");
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(addedColonDim, modColonDim).Kind);

        // Colon-separated With or Select Case requires Reset.
        var colonWith = SampleModule.Replace(
            "    y = y + 100",
            "    y = y: With ActiveSheet\r\n        Debug.Print .Name\r\n    End With"
        );
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, colonWith).Kind);

        var colonSelect = SampleModule.Replace(
            "    y = y + 100",
            "    y = y: Select Case y\r\n    Case 1: y = 2\r\n    End Select"
        );
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, colonSelect).Kind);
    }

    [Fact]
    public void RunToCursorUpdatesTrueStopWhenPaneWasPrePositionedOnTargetLine()
    {
        var tracker = new BreakStopTracker();
        var stop29 = new BreakLocation("proj1", "ModA", 29);
        var cursor33 = new BreakLocation("proj1", "ModA", 33);

        tracker.OnBreakPoll(stop29, nowMs: 1000, inNativeVbeMode: false, observedProcedure: "TargetSub");
        // User navigates caret to line 33 before pressing Ctrl+F8 (RunToCursor)
        tracker.NoteSurfaceNavigation(cursor33);
        tracker.NoteExecutionStep(
            nowMs: 1100,
            isSetNextStatement: false,
            preStepObservedPane: cursor33,
            isRunToCursor: true
        );

        var settled = tracker.OnBreakPoll(
            cursor33,
            nowMs: 1100 + BreakStopTracker.SameLocationStepTimeoutMs,
            inNativeVbeMode: false,
            observedProcedure: "TargetSub",
            observedLineCanCarryStatement: true
        );

        Assert.True(settled.StopChanged);
        Assert.Equal(33, tracker.TrueStop?.Line);
    }

    [Fact]
    public void NamedArgumentsWithColonEqualsDoNotSplitStatementsOrMaskInlineElseBlocks()
    {
        // Named arguments (`:=`) in a normal call are NOT statement-separator colons and stay Safe.
        var safeNamedArgs = SampleModule.Replace("    y = y + 100", "    TargetSub x:=1\r\n    y = y + 100");
        Assert.Equal(BreakModeEditKind.Safe, BreakModeEditPlan.Plan(SampleModule, safeNamedArgs).Kind);

        // Regression test: `Split(':')` used to tear `If y > 0 Then TargetSub x:=1 Else With ActiveSheet`
        // inside `x:=1`, hiding `Else With ActiveSheet` from ResetOnlyBlockRegex.
        var inlineElseWithBehindNamedArg = SampleModule.Replace(
            "    y = y + 100",
            "    If y > 0 Then TargetSub x:=1 Else With ActiveSheet\r\n        Debug.Print .Name\r\n    End With"
        );
        Assert.Equal(
            BreakModeEditKind.RequiresReset,
            BreakModeEditPlan.Plan(SampleModule, inlineElseWithBehindNamedArg).Kind
        );

        // Plain `If cond Then stmt1 Else With ...` and `If cond Then s1: s2 Else s3: Select Case ...` also require
        // Reset.
        var inlineElseWith = SampleModule.Replace(
            "    y = y + 100",
            "    If y > 0 Then y = 1 Else With ActiveSheet\r\n        Debug.Print .Name\r\n    End With"
        );
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, inlineElseWith).Kind);

        var inlineElseSelect = SampleModule.Replace(
            "    y = y + 100",
            "    If y > 0 Then y = 1: y = 2 Else y = 3: Select Case y\r\n    Case 3: y = 4\r\n    End Select"
        );
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, inlineElseSelect).Kind);

        // Modifying an existing `Dim` embedded in the `Else` branch of a single-line `If` requires Reset,
        // while adding a brand-new inline `Else Dim` is Safe.
        var addedElseDim = SampleModule.Replace("    y = y + 100", "    If y > 0 Then y = 1 Else Dim z As Long");
        Assert.Equal(BreakModeEditKind.Safe, BreakModeEditPlan.Plan(SampleModule, addedElseDim).Kind);
        var modifiedElseDim = addedElseDim.Replace("Dim z As Long", "Dim z As Double");
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(addedElseDim, modifiedElseDim).Kind);

        // Named argument `Param:=1` at the start of a line is NOT a line label `Param:`.
        Assert.False(BreakModeEditPlan.HasSharedLineLabel("    Param:=1", "    Param:=2"));
    }

    [Fact]
    public void MidLineRemCommentsMaskTrailingColonsAndResetKeywords()
    {
        var withMidLineRem = SampleModule.Replace(
            "    y = y + 100",
            "    y = y + 100: Rem With ActiveSheet: Select Case y: Public Sub Fake()"
        );
        Assert.Equal(BreakModeEditKind.Safe, BreakModeEditPlan.Plan(SampleModule, withMidLineRem).Kind);

        var withWholeLineRem = SampleModule.Replace(
            "    y = y + 100",
            "    Rem With ActiveSheet: Select Case y\r\n    y = y + 100"
        );
        Assert.Equal(BreakModeEditKind.Safe, BreakModeEditPlan.Plan(SampleModule, withWholeLineRem).Kind);

        // Trailing ` _` at the end of a `: Rem ... _` line IS a physical VBA continuation and requires Reset.
        var withRemContinuation = SampleModule.Replace(
            "    y = y + 100",
            "    y = y + 100: Rem comment continued _\r\n    y = y + 1"
        );
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, withRemContinuation).Kind);
    }

    [Fact]
    public void LargeRewriteExceedingDiffWindowClassifiesAsRequiresResetAndClampsMapLine()
    {
        var oldLines = new List<string> { "Option Explicit", "Public Sub Huge()" };
        var newLines = new List<string> { "Option Explicit", "Public Sub Huge()" };

        for (var i = 1; i <= 2200; i++)
        {
            oldLines.Add($"    Debug.Print {i}");
            newLines.Add($"    Debug.Print {i + 10000}");
        }

        oldLines.Add("End Sub");
        newLines.Add("End Sub");

        var oldText = string.Join("\r\n", oldLines);
        var newText = string.Join("\r\n", newLines);

        var plan = BreakModeEditPlan.Plan(oldText, newText);
        Assert.Equal(BreakModeEditKind.RequiresReset, plan.Kind);
        Assert.Contains("exceeds", plan.Reason ?? string.Empty, StringComparison.OrdinalIgnoreCase);

        var mapped = BreakModeEditPlan.MapLine(oldText, newText, 500);
        Assert.InRange(mapped, 1, newLines.Count);
    }

    [Theory]
    [InlineData("DefLng A-Z")]
    [InlineData("End Type")]
    [InlineData("End Enum")]
    public void DefTypeAndEndTypeOrEnumStatementsRequireReset(string statement)
    {
        var edited = SampleModule.Replace("    y = y + 100", $"    {statement}\r\n    y = y + 100");
        Assert.Equal(BreakModeEditKind.RequiresReset, BreakModeEditPlan.Plan(SampleModule, edited).Kind);
    }

    [Theory]
    [InlineData("procedure header or end modified", "procedureSignatureOrStructure")]
    [InlineData("procedure header or end added", "procedureSignatureOrStructure")]
    [InlineData("declarations section modified", "declarationsChanged")]
    [InlineData("declarations section edit added", "declarationsChanged")]
    [InlineData("existing local declaration modified or deleted", "existingLocalDeclaration")]
    [InlineData("line-continued statement modified", "lineContinuation")]
    [InlineData("line-continued statement added", "lineContinuation")]
    [InlineData("With or Select Case statement modified", "blockStructure")]
    [InlineData("With or Select Case statement added", "blockStructure")]
    [InlineData("rewrite exceeds break-mode diff window", "largeRewrite")]
    [InlineData("largeRewrite", "largeRewrite")]
    [InlineData("activeCallSite", "activeCallSite")]
    [InlineData(null, "general")]
    [InlineData("unexpected custom reason", "general")]
    public void ReasonCodeMapsAllPlannerAndRuntimeReasons(string? reason, string expectedCode) =>
        Assert.Equal(expectedCode, BreakModeEditPlan.ReasonCode(reason));

    [Fact]
    public void CodeTokenCasingDifferencesOnExistingDeclarationsDoNotTriggerSpuriousReset()
    {
        // VBE7 enforces its own keyword casing (`Dim`, `As`, `Long`) and project-wide identifier
        // symbol-table casing (`y` vs `Y`, `value` vs `Value`), whereas XLIDE's surface preserves
        // declaration casing via WithOurCasing or multi-line paste before recase. Pure code-token
        // casing differences must be treated as NoChange (or skipped from diff windows) so they
        // never call ReplaceLine on an existing Dim/Sub header in Break Mode (#607).
        var caseOnlyOnDim = SampleModule.Replace("    Dim y As Long", "    dim Y as long");
        Assert.Equal(BreakModeEditKind.NoChange, BreakModeEditPlan.Plan(SampleModule, caseOnlyOnDim).Kind);

        var caseOnDimPlusSafeEdit = SampleModule
            .Replace("    Dim y As Long", "    dim Y as long")
            .Replace("    y = y + 100", "    Y = Y + 250");
        var plan = BreakModeEditPlan.Plan(SampleModule, caseOnDimPlusSafeEdit);
        Assert.Equal(BreakModeEditKind.Safe, plan.Kind);
        Assert.Single(plan.Changes);
        Assert.Equal("    Y = Y + 250", plan.Changes[0].Text);
    }

    [Fact]
    public void StringLiteralAndCommentCasingChangesRemainRealBreakModeEdits()
    {
        const string baseline = "Option Explicit\r\n"
            + "Public Sub Greet()\r\n"
            + "    Dim msg As String\r\n"
            + "    ' hello note\r\n"
            + "    msg = \"hello\"\r\n"
            + "End Sub";

        var stringCaseChanged = baseline.Replace("msg = \"hello\"", "msg = \"HELLO\"");
        var strPlan = BreakModeEditPlan.Plan(baseline, stringCaseChanged);
        Assert.Equal(BreakModeEditKind.Safe, strPlan.Kind);
        Assert.Single(strPlan.Changes);

        var commentCaseChanged = baseline.Replace("    ' hello note", "    ' HELLO NOTE");
        var commentPlan = BreakModeEditPlan.Plan(baseline, commentCaseChanged);
        Assert.Equal(BreakModeEditKind.Safe, commentPlan.Kind);
        Assert.Single(commentPlan.Changes);
    }

    [Fact]
    public void MapLineAdvancesPastCommentedOrDeletedStopOntoNextExecutableStatementInSameProcedure()
    {
        const string baseline = "Option Explicit\r\n"
            + "Public Function ComputeSubtotal(ByVal baseVal As Long) As Long\r\n"
            + "    Dim subtotal As Long\r\n"
            + "    subtotal = baseVal + 20\r\n"
            + "    Stop\r\n"
            + "    subtotal = subtotal + 10\r\n"
            + "    ComputeSubtotal = subtotal\r\n"
            + "End Function\r\n"
            + "Public Sub NextProc()\r\n"
            + "    Debug.Print 1\r\n"
            + "End Sub";

        // Commenting out `Stop` (line 5) -> `'Stop` moves the stop marker down to line 6 (`subtotal = subtotal + 10`).
        var commentedStop = baseline.Replace("    Stop", "    'Stop");
        Assert.Equal(6, BreakModeEditPlan.MapLine(baseline, commentedStop, 5));

        // Reverse caret mapping with preferExecutable: false stays on line 5 rather than jumping.
        Assert.Equal(5, BreakModeEditPlan.MapLine(commentedStop, baseline, 5, preferExecutable: false));

        // Deleting `Stop` when a blank line and comment follow moves down to `subtotal = subtotal + 10`.
        var deletedStopWithGap = baseline.Replace("    Stop\r\n", "\r\n    ' gap comment\r\n");
        Assert.Equal(7, BreakModeEditPlan.MapLine(baseline, deletedStopWithGap, 5));

        // Commenting out the final assignment (`ComputeSubtotal = subtotal`, line 7) moves to `End Function` (line 8).
        var commentedLastStmt = baseline.Replace("    ComputeSubtotal = subtotal", "    'ComputeSubtotal = subtotal");
        Assert.Equal(8, BreakModeEditPlan.MapLine(baseline, commentedLastStmt, 7));

        // Malformed procedure missing End Function never bleeds across the next Public Sub header.
        const string malformedBase = "Public Sub FirstProc()\r\n"
            + "    Stop\r\n"
            + "Public Sub NextProc()\r\n"
            + "    Debug.Print 1\r\n"
            + "End Sub";
        var malformedCommented = malformedBase.Replace("    Stop", "    'Stop");
        Assert.Equal(2, BreakModeEditPlan.MapLine(malformedBase, malformedCommented, 2));
    }
}
