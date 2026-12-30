using System.Runtime.InteropServices;
using System.Runtime.InteropServices.Marshalling;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Core.Engine;
using Xlide.Vbe.Core.Hosting;
using Xlide.Vbe.Core.Sync;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Editor;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Sync;

namespace Xlide.Vbe.Shim.AddIn;

internal sealed partial class AddInSession
{
    private sealed class ResumedDragState
    {
        public required string Module { get; init; }
        public string? ProjectName { get; init; }
        public int? Line { get; init; }
        public string? Member { get; init; }
        public int? Kind { get; init; }
        public bool IsProjectMap { get; init; }
        public double LastClientX { get; set; }
        public double LastClientY { get; set; }
    }

    private ResumedDragState? _resumedDrag;
    private System.Threading.Timer? _resumedDragTimer;
    private int _resumedDragPollQueued;

    private void BeginResumedDrag(ResumedDragState state, double clientX, double clientY)
    {
        CancelResumedDrag(notifyPage: false);
        state.LastClientX = clientX;
        state.LastClientY = clientY;
        _resumedDrag = state;
        _editorSurface?.ResumeDocumentDrag(
            "start",
            state.Module,
            state.ProjectName,
            state.Line,
            state.Member,
            state.Kind,
            state.IsProjectMap,
            clientX,
            clientY
        );
        _resumedDragTimer = new System.Threading.Timer(
            _ =>
            {
                if (Interlocked.Exchange(ref _resumedDragPollQueued, 1) == 0)
                {
                    if (_editorSurface?.RunOnHostThread(PollResumedDrag) != true)
                    {
                        Interlocked.Exchange(ref _resumedDragPollQueued, 0);
                    }
                }
            },
            null,
            16,
            16
        );
    }

    private void CancelResumedDrag(bool notifyPage)
    {
        _resumedDragTimer?.Dispose();
        _resumedDragTimer = null;
        Interlocked.Exchange(ref _resumedDragPollQueued, 0);
        var active = _resumedDrag;
        _resumedDrag = null;

        if (notifyPage && active is not null)
        {
            _editorSurface?.ResumeDocumentDrag(
                "cancel",
                active.Module,
                active.ProjectName,
                active.Line,
                active.Member,
                active.Kind,
                active.IsProjectMap,
                active.LastClientX,
                active.LastClientY
            );
        }
    }

    private void PollResumedDrag()
    {
        Interlocked.Exchange(ref _resumedDragPollQueued, 0);
        var state = _resumedDrag;

        if (state is null)
        {
            return;
        }

        var reentryHwnd = _editorSurface?.SurfaceWindow ?? 0;

        if (reentryHwnd == 0 || Interop.ShellFileDrag.IsEscapeDown())
        {
            CancelResumedDrag(notifyPage: true);
            return;
        }

        if (!Interop.ShellFileDrag.TryGetCursorPosition(out var sx, out var sy))
        {
            return;
        }

        var inside = Interop.ShellFileDrag.IsPointInsideWindow(reentryHwnd, sx, sy);

        if (!Interop.ShellFileDrag.IsMouseButtonDown())
        {
            CancelResumedDrag(notifyPage: false);

            if (inside && Interop.ShellFileDrag.TryScreenToClientCss(reentryHwnd, sx, sy, out var dropX, out var dropY))
            {
                _editorSurface?.ResumeDocumentDrag(
                    "drop",
                    state.Module,
                    state.ProjectName,
                    state.Line,
                    state.Member,
                    state.Kind,
                    state.IsProjectMap,
                    dropX,
                    dropY
                );
            }

            else
            {
                _editorSurface?.ResumeDocumentDrag(
                    "cancel",
                    state.Module,
                    state.ProjectName,
                    state.Line,
                    state.Member,
                    state.Kind,
                    state.IsProjectMap,
                    state.LastClientX,
                    state.LastClientY
                );
            }

            return;
        }

        if (!inside)
        {
            CancelResumedDrag(notifyPage: true);

            if (state.IsProjectMap)
            {
                StartProjectReferenceMapDrag(state.ProjectName ?? string.Empty);
            }

            else
            {
                StartComponentExternalDrag(
                    state.Module,
                    state.ProjectName,
                    Interop.ShellFileDrag.IsShiftDown(),
                    state.Line,
                    state.Member
                );
            }

            return;
        }

        if (
            Interop.ShellFileDrag.TryScreenToClientCss(reentryHwnd, sx, sy, out var cx, out var cy)
            && (Math.Abs(cx - state.LastClientX) >= 0.5 || Math.Abs(cy - state.LastClientY) >= 0.5)
        )
        {
            state.LastClientX = cx;
            state.LastClientY = cy;
            _editorSurface?.ResumeDocumentDrag(
                "move",
                state.Module,
                state.ProjectName,
                state.Line,
                state.Member,
                state.Kind,
                state.IsProjectMap,
                cx,
                cy
            );
        }
    }

    private void StartProjectReferenceMapDrag(string projectName)
    {
        CancelResumedDrag(notifyPage: false);

        if (!Interop.ShellFileDrag.IsMouseButtonDown())
        {
            return;
        }

        var reentryHwnd = _editorSurface?.SurfaceWindow ?? 0;
        var stagingFolder = string.Empty;

        try
        {
            var map = BuildProjectReferenceMap(projectName, out var error);

            if (map is null)
            {
                if (!string.IsNullOrWhiteSpace(error))
                {
                    _editorSurface?.Notify(error);
                }

                return;
            }

            var content = ReferenceMapBuilder.FormatMarkdown(map, crossModuleOnly: false, includeUnreferenced: true);
            Interop.ShellFileDrag.SweepStaleStagingDirectories(TimeSpan.FromMinutes(10));
            stagingFolder = Path.Combine(
                Path.GetTempPath(),
                $"{Interop.ShellFileDrag.TempDirectoryPrefix}{Guid.NewGuid():N}"
            );
            Directory.CreateDirectory(stagingFolder);
            var baseName = Path.GetFileNameWithoutExtension(map.Project);
            var safeBase = string.Concat(
                baseName.Select(
                    ch => Path
                        .GetInvalidFileNameChars()
                        .Contains(ch)
                        ? '_'
                        : ch
                )
            );

            if (string.IsNullOrWhiteSpace(safeBase))
            {
                safeBase = "project";
            }

            var txtPath = Path.Combine(stagingFolder, $"{safeBase}_reference_map.txt");
            File.WriteAllText(txtPath, content, new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

            var dropped = Interop.ShellFileDrag.TryDragFiles(
                CodePaneTracker.MainWindow(),
                reentryHwnd,
                [txtPath],
                out _,
                out var reentered,
                out var screenX,
                out var screenY
            );

            if (dropped)
            {
                _dragStagingFolders.Add(stagingFolder);
                Log.Info($"referenceMap drag-export: dropped {Path.GetFileName(txtPath)} for {map.Project}");
            }

            else
            {
                TryDeleteDirectory(stagingFolder);

                if (
                    reentered
                    && Interop.ShellFileDrag.IsMouseButtonDown()
                    && Interop.ShellFileDrag.TryScreenToClientCss(reentryHwnd, screenX, screenY, out var cx, out var cy)
                )
                {
                    BeginResumedDrag(
                        new ResumedDragState
                        {
                            Module = string.Empty,
                            ProjectName = map.Project,
                            IsProjectMap = true
                        },
                        cx,
                        cy
                    );
                }
            }
        }

        catch (Exception ex)
        {
            Log.Error($"referenceMap drag-export: failed for {projectName}", ex);
            TryDeleteDirectory(stagingFolder);
        }
    }

    internal string? ExportComponentToPath(
        string component,
        string? projectId,
        string destinationPath,
        out string actualName
    )
    {
        actualName = component;

        if (string.IsNullOrWhiteSpace(component))
        {
            return "no module was named";
        }

        if (string.IsNullOrWhiteSpace(destinationPath))
        {
            return "no destination path was named";
        }

        _editorSurface?.FlushEdits();
        using var target = FindComponent(component, projectId, out var foundInExport);

        if (target is null)
        {
            return $"'{component}' is not a component of this project";
        }

        actualName = target.GetString("Name") ?? component;
        var kind = target.GetInt32("Type");
        var exportDisplay = DisplayFromProjectId(foundInExport ?? projectId);
        var pendingBody = _editorSurface?.TryGetPendingDocText(actualName, exportDisplay, out var pendExportPath)
            == true
            ? pendExportPath
            : null;
        Sync.ModuleSyncService.ExportComponentToFile(target, actualName, kind, destinationPath, pendingBody);
        return null;
    }

    internal string? StageComponentForDrag(
        string component,
        string? projectId,
        bool asText,
        out string stagingFolder,
        out List<string> stagedFiles,
        out string actualName
    ) => StageComponentForDrag(component, projectId, asText, out stagingFolder, out stagedFiles, out actualName, out _);

    internal string? StageComponentForDrag(
        string component,
        string? projectId,
        bool asText,
        out string stagingFolder,
        out List<string> stagedFiles,
        out string actualName,
        out int componentKind
    )
    {
        stagingFolder = string.Empty;
        stagedFiles = [];
        actualName = component;
        componentKind = 0;

        if (string.IsNullOrWhiteSpace(component))
        {
            return "no module was named";
        }

        _editorSurface?.FlushEdits();
        using var target = FindComponent(component, projectId, out var foundInStage);

        if (target is null)
        {
            return $"'{component}' is not a component of this project";
        }

        actualName = target.GetString("Name") ?? component;
        var kind = target.GetInt32("Type");
        componentKind = kind;
        var (ext, _) = ExportFilterForKind(kind);
        var chosenExt = asText ? "txt" : ext;

        Interop.ShellFileDrag.SweepStaleStagingDirectories(TimeSpan.FromMinutes(10));
        stagingFolder = Path.Combine(
            Path.GetTempPath(),
            $"{Interop.ShellFileDrag.TempDirectoryPrefix}{Guid.NewGuid():N}"
        );
        Directory.CreateDirectory(stagingFolder);
        var primaryPath = Path.Combine(stagingFolder, $"{actualName}.{chosenExt}");
        var stageDisplay = DisplayFromProjectId(foundInStage ?? projectId);
        var pendingStageBody = _editorSurface?.TryGetPendingDocText(actualName, stageDisplay, out var pendStage) == true
            ? pendStage
            : null;
        Sync.ModuleSyncService.ExportComponentToFile(target, actualName, kind, primaryPath, pendingStageBody);
        stagedFiles.Add(primaryPath);

        if (!asText && kind == 3)
        {
            var sidecarPath = Path.Combine(stagingFolder, $"{actualName}.frx");

            if (File.Exists(sidecarPath))
            {
                stagedFiles.Add(sidecarPath);
            }
        }

        return null;
    }

    private void StartComponentExternalDrag(
        string component,
        string? projectName,
        bool asText,
        int? line,
        string? member
    )
    {
        CancelResumedDrag(notifyPage: false);

        if (!Interop.ShellFileDrag.IsMouseButtonDown())
        {
            return;
        }

        var projectId = ProjectIdFromDisplay(projectName);

        if (!string.IsNullOrWhiteSpace(projectName) && projectId is null)
        {
            return;
        }

        var reentryHwnd = _editorSurface?.SurfaceWindow ?? 0;

        if (line.HasValue)
        {
            var procStagingFolder = string.Empty;

            try
            {
                _editorSurface?.FlushEdits();
                using var target = FindComponent(component, projectId, out var foundInProcDrag);

                if (target is null)
                {
                    return;
                }

                var procDragDisplay = DisplayFromProjectId(foundInProcDrag ?? projectId) ?? projectName;
                string source;

                if (_editorSurface?.TryGetPendingDocText(component, procDragDisplay, out var pendingProcDrag) == true)
                {
                    source = pendingProcDrag;
                }

                else
                {
                    using var codeModule = target.GetObject("CodeModule");
                    var lineCount = codeModule?.GetInt32("CountOfLines") ?? 0;
                    source = lineCount > 0
                        ? codeModule!.GetStringIndexed("Lines", 1, lineCount) ?? string.Empty
                        : string.Empty;
                }

                var procText = Xlide.Vbe.Core.Editor.ProcedureTextExtractor.Extract(source, line.Value, member);

                if (string.IsNullOrEmpty(procText))
                {
                    Log.Info($"drag-text: no procedure text found for {component}:{line.Value} ({member})");
                    return;
                }

                if (!asText)
                {
                    // Default external drag on a Sub/Function/Property stages it as a .txt file;
                    // holding Shift drags raw CF_UNICODETEXT directly into text editors or chats.
                    Interop.ShellFileDrag.SweepStaleStagingDirectories(TimeSpan.FromMinutes(10));
                    procStagingFolder = Path.Combine(
                        Path.GetTempPath(),
                        $"{Interop.ShellFileDrag.TempDirectoryPrefix}{Guid.NewGuid():N}"
                    );
                    Directory.CreateDirectory(procStagingFolder);
                    var rawBaseName = string.IsNullOrWhiteSpace(member) ? $"{component}_L{line.Value}" : member.Trim();
                    var safeBaseName = string.Concat(
                        rawBaseName.Select(
                            ch => Path
                                .GetInvalidFileNameChars()
                                .Contains(ch)
                                ? '_'
                                : ch
                        )
                    );

                    if (string.IsNullOrWhiteSpace(safeBaseName))
                    {
                        safeBaseName = "procedure";
                    }

                    var txtPath = Path.Combine(procStagingFolder, $"{safeBaseName}.txt");
                    File.WriteAllText(
                        txtPath,
                        procText,
                        new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: false)
                    );

                    var droppedFile = Interop.ShellFileDrag.TryDragFiles(
                        CodePaneTracker.MainWindow(),
                        reentryHwnd,
                        [txtPath],
                        out _,
                        out var reenteredFile,
                        out var fileScreenX,
                        out var fileScreenY
                    );

                    if (droppedFile)
                    {
                        _dragStagingFolders.Add(procStagingFolder);
                        Log.Info($"drag-export: dropped {Path.GetFileName(txtPath)} ({procText.Length} chars)");
                    }

                    else
                    {
                        TryDeleteDirectory(procStagingFolder);

                        if (
                            reenteredFile
                            && Interop.ShellFileDrag.IsMouseButtonDown()
                            && Interop.ShellFileDrag.TryScreenToClientCss(
                                reentryHwnd,
                                fileScreenX,
                                fileScreenY,
                                out var fcx,
                                out var fcy
                            )
                        )
                        {
                            BeginResumedDrag(
                                new ResumedDragState
                                {
                                    Module = component,
                                    ProjectName = projectName,
                                    Line = line,
                                    Member = member
                                },
                                fcx,
                                fcy
                            );
                        }
                    }

                    return;
                }

                var droppedText = Interop.ShellFileDrag.TryDragText(
                    reentryHwnd,
                    procText,
                    out _,
                    out var reenteredText,
                    out var textScreenX,
                    out var textScreenY
                );

                if (droppedText)
                {
                    Log.Info($"drag-text: dropped {component}.{member ?? $"L{line.Value}"} ({procText.Length} chars)");
                }

                else if (
                    reenteredText
                    && Interop.ShellFileDrag.IsMouseButtonDown()
                    && Interop.ShellFileDrag.TryScreenToClientCss(
                        reentryHwnd,
                        textScreenX,
                        textScreenY,
                        out var cx,
                        out var cy
                    )
                )
                {
                    BeginResumedDrag(
                        new ResumedDragState
                        {
                            Module = component,
                            ProjectName = projectName,
                            Line = line,
                            Member = member
                        },
                        cx,
                        cy
                    );
                }
            }

            catch (Exception ex)
            {
                Log.Warn($"drag-text: failed for {component} ({ex.Message.Trim()})");
                TryDeleteDirectory(procStagingFolder);
            }

            return;
        }

        var stagingFolder = string.Empty;

        try
        {
            if (
                StageComponentForDrag(
                    component,
                    projectId,
                    asText,
                    out stagingFolder,
                    out var stagedFiles,
                    out var actualName,
                    out var componentKind
                ) is { } refused
            )
            {
                Log.Info($"drag-export: refused for {component} ({refused})");
                TryDeleteDirectory(stagingFolder);
                return;
            }

            var dropped = Interop.ShellFileDrag.TryDragFiles(
                CodePaneTracker.MainWindow(),
                reentryHwnd,
                stagedFiles,
                out _,
                out var reentered,
                out var screenX,
                out var screenY
            );

            if (dropped)
            {
                _dragStagingFolders.Add(stagingFolder);
                Log.Info(
                    $"drag-export: dropped {actualName} ({string.Join(", ", stagedFiles.Select(Path.GetFileName))})"
                );
            }

            else
            {
                TryDeleteDirectory(stagingFolder);

                if (
                    reentered
                    && Interop.ShellFileDrag.IsMouseButtonDown()
                    && Interop.ShellFileDrag.TryScreenToClientCss(reentryHwnd, screenX, screenY, out var cx, out var cy)
                )
                {
                    BeginResumedDrag(
                        new ResumedDragState
                        {
                            Module = component,
                            ProjectName = projectName,
                            Kind = componentKind
                        },
                        cx,
                        cy
                    );
                }
            }
        }

        catch (Exception ex)
        {
            Log.Warn($"drag-export: failed for {component} ({ex.Message.Trim()})");
            TryDeleteDirectory(stagingFolder);
        }
    }

    private static void TryDeleteDirectory(string? path)
    {
        if (string.IsNullOrEmpty(path))
        {
            return;
        }

        try
        {
            if (Directory.Exists(path))
            {
                Directory.Delete(path, recursive: true);
            }
        }

        catch
        {
            // Best-effort cleanup.
        }
    }
}
