using Xlide.Vbe.Core.Editor;
using Xunit;

namespace Xlide.Vbe.Core.Tests;

public sealed class ReferenceMapBuilderTests
{
    [Fact]
    public void DetectsCrossModuleQualifiedUnqualifiedAndTypedClassCalls()
    {
        var modules = new List<ReferenceMapSourceModule>
        {
            new(
                "ModMain",
                1,
                """
                Option Explicit

                Public Sub RunAll()
                    Dim svc As WorkerClass
                    Set svc = New WorkerClass
                    HelperSub
                    ModUtils.FormatOutput "ignored HelperSub in string"
                    ' HelperSub in comment should be ignored
                    svc.ExecuteTask
                    InternalStep
                End Sub

                Private Sub InternalStep()
                End Sub

                Public Sub UnusedEntry()
                End Sub
                """
            ),
            new(
                "ModUtils",
                1,
                """
                Public Sub HelperSub()
                End Sub

                Public Function FormatOutput(ByVal text As String) As String
                    FormatOutput = UCase(text)
                End Function
                """
            ),
            new(
                "WorkerClass",
                2,
                """
                Private Sub Class_Initialize()
                End Sub

                Public Sub ExecuteTask()
                    ModUtils.HelperSub
                End Sub
                """
            )
        };

        var map = ReferenceMapBuilder.Build("DemoBook.xlsm", modules);

        Assert.Equal("DemoBook.xlsm", map.Project);
        Assert.Equal(3, map.Modules.Length);
        Assert.Equal(7, map.Procedures.Length);

        // Unqualified cross-module call: ModMain.RunAll -> ModUtils.HelperSub
        Assert.Contains(
            map.Edges,
            e => e.FromModule == "ModMain"
                && e.FromProcedure == "RunAll"
                && e.ToModule == "ModUtils"
                && e.ToProcedure == "HelperSub"
                && e.CrossModule
        );

        // Qualified cross-module call: ModMain.RunAll -> ModUtils.FormatOutput
        Assert.Contains(
            map.Edges,
            e => e.FromModule == "ModMain"
                && e.FromProcedure == "RunAll"
                && e.ToModule == "ModUtils"
                && e.ToProcedure == "FormatOutput"
                && e.CrossModule
        );

        // Typed class method call: ModMain.RunAll -> WorkerClass.ExecuteTask
        Assert.Contains(
            map.Edges,
            e => e.FromModule == "ModMain"
                && e.FromProcedure == "RunAll"
                && e.ToModule == "WorkerClass"
                && e.ToProcedure == "ExecuteTask"
                && e.CrossModule
        );

        // Same-module call: ModMain.RunAll -> ModMain.InternalStep
        Assert.Contains(
            map.Edges,
            e => e.FromModule == "ModMain"
                && e.FromProcedure == "RunAll"
                && e.ToModule == "ModMain"
                && e.ToProcedure == "InternalStep"
                && !e.CrossModule
        );

        // Function return assignment `FormatOutput = ...` must not be counted as a recursive call
        Assert.DoesNotContain(
            map.Edges,
            e => e.FromModule == "ModUtils"
                && e.FromProcedure == "FormatOutput"
                && e.ToModule == "ModUtils"
                && e.ToProcedure == "FormatOutput"
        );

        // Markdown output includes Unreferenced Procedures (ModMain.UnusedEntry, ModMain.RunAll) but excludes
        // Class_Initialize
        var md = ReferenceMapBuilder.FormatMarkdown(map, crossModuleOnly: true, includeUnreferenced: true);
        Assert.Contains("`ModMain.UnusedEntry`", md);
        Assert.DoesNotContain("Class_Initialize", md);
    }

    [Fact]
    public void BuildTracksUnicodeProceduresClassesAndEdges()
    {
        var sources = new[]
        {
            new ReferenceMapSourceModule(
                "Mod主処理",
                1,
                """
                Public Sub sb試験()
                    Dim 顧客 As 顧客クラス
                    Set 顧客 = New 顧客クラス
                    顧客.集計
                    Mod補助.sbCafé
                End Sub
                """
            ),
            new ReferenceMapSourceModule(
                "顧客クラス",
                2,
                """
                Public Sub 集計()
                End Sub
                """
            ),
            new ReferenceMapSourceModule(
                "Mod補助",
                1,
                """
                Public Sub sbCafé()
                End Sub
                """
            ),
        };

        var map = ReferenceMapBuilder.Build("UnicodeBook.xlsm", sources);

        Assert.Contains(map.Procedures, p => p.Module == "Mod主処理" && p.Name == "sb試験");
        Assert.Contains(map.Procedures, p => p.Module == "顧客クラス" && p.Name == "集計");
        Assert.Contains(map.Procedures, p => p.Module == "Mod補助" && p.Name == "sbCafé");

        Assert.Contains(
            map.Edges,
            e => e.FromModule == "Mod主処理"
                && e.FromProcedure == "sb試験"
                && e.ToModule == "顧客クラス"
                && e.ToProcedure == "集計"
                && e.CrossModule
        );
        Assert.Contains(
            map.Edges,
            e => e.FromModule == "Mod主処理"
                && e.FromProcedure == "sb試験"
                && e.ToModule == "Mod補助"
                && e.ToProcedure == "sbCafé"
                && e.CrossModule
        );
    }

    [Fact]
    public void BuildTracksJapaneseSameModuleCallsAndCombiningMarksIssue542()
    {
        var sources = new[]
        {
            new ReferenceMapSourceModule(
                "Module1",
                1,
                """
                Sub Main()
                    Call 印刷
                End Sub

                Sub 集計()
                    Call 印刷
                End Sub

                Static Public Sub 印刷()
                End Sub
                """
            )
        };

        var map = ReferenceMapBuilder.Build("JpBook.xlsm", sources);

        Assert.Contains(map.Procedures, p => p.Module == "Module1" && p.Name == "Main");
        Assert.Contains(map.Procedures, p => p.Module == "Module1" && p.Name == "集計");
        Assert.Contains(map.Procedures, p => p.Module == "Module1" && p.Name == "印刷");

        Assert.Contains(
            map.Edges,
            e => e.FromModule == "Module1"
                && e.FromProcedure == "Main"
                && e.ToModule == "Module1"
                && e.ToProcedure == "印刷"
                && !e.CrossModule
        );
        Assert.Contains(
            map.Edges,
            e => e.FromModule == "Module1"
                && e.FromProcedure == "集計"
                && e.ToModule == "Module1"
                && e.ToProcedure == "印刷"
                && !e.CrossModule
        );
    }
}
