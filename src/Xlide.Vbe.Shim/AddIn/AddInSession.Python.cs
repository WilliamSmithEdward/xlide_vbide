using System.Text.Json;
using Xlide.Vbe.Core.Python;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.Python;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * PYTHON IN EXCEL: the code of every =PY(...) cell, each editable in a tab of its own.
 *
 * A Python cell is an ordinary formula (PythonCells in Core says how it reads and writes), so the
 * object model is enough: SpecialCells finds a sheet's formulas, one Formula2 read per block of
 * them finds the Python among them, and writing Formula2 puts code back. Excel runs the code in
 * Microsoft's cloud when the cell is written, and the cell shows #BUSY! until the answer is back;
 * the page asks again for what the cell shows.
 *
 * Code goes only into a cell that holds Python already or holds nothing: never over a value or
 * another formula, whatever the page asks.
 *
 * The tabs are the defined names' tabs with another face, and the requests come over the names
 * channel with a "python." prefix: one list, one slot, one apply-then-save.
 *
 * Every call here runs on the host thread: the page's messages arrive there.
 */
internal sealed partial class AddInSession
{
    private const string PythonActionPrefix = "python.";

    /// <summary>xlCellTypeFormulas.</summary>
    private const int CellTypeFormulas = -4123;

    /// <summary>How many cells one Formula2 read takes at most, so a sheet of formulas is read in pieces.</summary>
    private const int PythonScanChunkCells = 200_000;

    private string HandlePythonOnHost(string action, IReadOnlyDictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var project);
        args.TryGetValue("cell", out var cell);

        if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
        {
            return string.Equals(action, "list", StringComparison.OrdinalIgnoreCase)
                ? JsonSerializer.Serialize(new PythonListReply(true, HostApp.Name, [], null), PythonJsonContext.Default.PythonListReply)
                : PythonMutation(false, action, project, cell, null, "Python cells belong to Excel workbooks.", null, null);
        }

        switch (action.ToLowerInvariant())
        {
            case "list":
                return JsonSerializer.Serialize(GatherPythonCells(), PythonJsonContext.Default.PythonListReply);
            case "check":
                return CheckPythonCell(project, cell);
            case "open":
                return OpenPythonCell(project, cell, args.TryGetValue("allowEmpty", out var allow) && allow == "1");
            case "update":
                return WritePythonCell(project, cell, ReadPythonBody(body));
            case "clear":
                return ClearPythonCell(project, cell);
            case "show":
                return ShowPythonCell(project, cell);
            case "peek":
                return PeekPythonCell(project, cell);
            default:
                return PythonMutation(false, action, project, cell, null, $"Unknown Python action '{action}'.", null, null);
        }
    }

    private static PythonWriteBody ReadPythonBody(string body) =>
        string.IsNullOrWhiteSpace(body)
            ? new PythonWriteBody(null, null)
            : JsonSerializer.Deserialize(body, PythonJsonContext.Default.PythonWriteBody) ?? new PythonWriteBody(null, null);

    private PythonListReply GatherPythonCells()
    {
        var results = new List<PythonWorkbookReply>();
        var openBooks = SnapshotOpenWorkbooks();
        try
        {
            foreach (var projectId in GetOrderedPowerQueryProjectIds(null))
            {
                var display = DisplayFromProjectId(projectId);
                if (string.IsNullOrWhiteSpace(display) || IsProjectIgnored(projectId, display))
                {
                    continue;
                }

                if (openBooks.TryGetValue(display, out var book))
                {
                    results.Add(ReadWorkbookPython(book, projectId, display));
                    continue;
                }

                using var addIn = FindWorkbookWithRetry(display);
                if (addIn is not null)
                {
                    results.Add(ReadWorkbookPython(addIn, projectId, display));
                }
            }
        }
        finally
        {
            DisposeWorkbookMap(openBooks);
        }

        return new PythonListReply(true, HostApp.Name, [.. results], null);
    }

    /// <summary>Every Python cell of a workbook, in the order Excel runs them.</summary>
    private static PythonWorkbookReply ReadWorkbookPython(DispatchObject book, string projectId, string display)
    {
        var found = new List<(int Sheet, int Row, int Column, PythonCellReply Cell)>();
        var unread = new List<string>();
        try
        {
            using var sheets = book.GetObject("Worksheets");
            var count = sheets?.GetInt32("Count") ?? 0;
            for (var i = 1; i <= count; i++)
            {
                using var sheet = sheets!.GetItem(i);
                if (sheet is null)
                {
                    continue;
                }

                var sheetName = sheet.GetString("Name") ?? $"Sheet{i}";
                try
                {
                    foreach (var (row, column, code, output) in ScanSheetForPython(sheet))
                    {
                        var address = PythonCells.Address(row, column);
                        found.Add((i, row, column, new PythonCellReply(
                            PythonCells.FullName(sheetName, address), sheetName, address, code, (int)output, ShownText(sheet, address), 0)));
                    }
                }
                catch (Exception ex)
                {
                    // One sheet that cannot be read is named, not the workbook's whole list lost.
                    Log.Verbose($"python: sheet '{sheetName}' of {display} unreadable: {ex.Message}");
                    unread.Add(sheetName);
                }
            }
        }
        catch (Exception ex)
        {
            return new PythonWorkbookReply(projectId, display, [], $"The Python cells of '{display}' could not be read: {ex.Message}");
        }

        var ordered = found
            .OrderBy(f => f.Sheet).ThenBy(f => f.Row).ThenBy(f => f.Column)
            .Select((f, index) => f.Cell with { Order = index + 1 })
            .ToArray();
        var refusal = unread.Count == 0
            ? null
            : $"Python cells on {string.Join(", ", unread)} could not be read, so they are not listed.";
        return new PythonWorkbookReply(projectId, display, ordered, refusal);
    }

    /// <summary>A sheet's Python cells: its formula cells, read a block at a time, kept when they are PY.</summary>
    private static IEnumerable<(int Row, int Column, string Code, PythonOutput Output)> ScanSheetForPython(DispatchObject sheet)
    {
        using var cells = sheet.GetObject("Cells");
        DispatchObject? formulas;
        try
        {
            formulas = cells?.CallObject("SpecialCells", CellTypeFormulas);
        }
        catch
        {
            // "No cells were found": a sheet without one formula.
            yield break;
        }

        using (formulas)
        {
            if (formulas is null)
            {
                yield break;
            }

            using var areas = formulas.GetObject("Areas");
            var areaCount = areas?.GetInt32("Count") ?? 0;
            for (var a = 1; a <= areaCount; a++)
            {
                using var area = areas!.GetItem(a);
                if (area is null)
                {
                    continue;
                }

                var top = area.GetInt32("Row");
                var left = area.GetInt32("Column");
                int rows;
                int columns;
                using (var rowSet = area.GetObject("Rows"))
                {
                    rows = rowSet?.GetInt32("Count") ?? 0;
                }

                using (var columnSet = area.GetObject("Columns"))
                {
                    columns = columnSet?.GetInt32("Count") ?? 0;
                }

                if (rows == 0 || columns == 0)
                {
                    continue;
                }

                var step = Math.Max(1, PythonScanChunkCells / columns);
                for (var first = 0; first < rows; first += step)
                {
                    var take = Math.Min(step, rows - first);
                    ComCellValue[][] matrix;
                    if (first == 0 && take == rows)
                    {
                        matrix = area.ReadRangeMatrix("Formula2", rows, columns);
                    }
                    else
                    {
                        using var moved = area.CallObject("Offset", first, 0);
                        using var piece = moved?.CallObject("Resize", take, columns);
                        if (piece is null)
                        {
                            continue;
                        }

                        matrix = piece.ReadRangeMatrix("Formula2", take, columns);
                    }

                    for (var r = 0; r < matrix.Length; r++)
                    {
                        var line = matrix[r];
                        for (var c = 0; c < line.Length; c++)
                        {
                            if (line[c].Kind == ComCellKind.String
                                && PythonCells.TryParse(line[c].Text, out var code, out var output))
                            {
                                yield return (top + first + r, left + c, code, output);
                            }
                        }
                    }
                }
            }
        }
    }

    /// <summary>What a cell shows (Range.Text), or null when it cannot be read.</summary>
    private static string? ShownText(DispatchObject sheet, string address)
    {
        try
        {
            using var range = sheet.CallObject("Range", address);
            return range is not null && range.TryGetString("Text", out var text) ? text : null;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>The worksheet and cell a request names, or a refusal saying why there is none.</summary>
    private static (DispatchObject? Sheet, DispatchObject? Range, string FullName, string? Refusal) ResolvePythonCell(
        DispatchObject book, string display, string? cell)
    {
        if (!PythonCells.TryParseCell(cell, out var sheetName, out var address))
        {
            return (null, null, cell ?? string.Empty, $"'{cell}' is not a cell. Write one as Sheet1!B2.");
        }

        DispatchObject? sheet = null;
        try
        {
            using var sheets = book.GetObject("Worksheets");
            if (sheetName is null)
            {
                // No sheet given: the sheet in front, as Excel's own Go To reads a bare address.
                sheet = book.GetObject("ActiveSheet");
                sheetName = sheet?.GetString("Name");
            }
            else
            {
                sheet = sheets?.GetItem(sheetName);
            }
        }
        catch
        {
            sheet?.Dispose();
            sheet = null;
        }

        if (sheet is null || sheetName is null)
        {
            return (null, null, cell ?? string.Empty, $"There is no worksheet called '{sheetName}' in {display}.");
        }

        var fullName = PythonCells.FullName(sheetName, address);
        var range = sheet.CallObject("Range", address);
        if (range is null)
        {
            sheet.Dispose();
            return (null, null, fullName, $"{fullName} could not be reached in {display}.");
        }

        return (sheet, range, fullName, null);
    }

    /// <summary>What a cell holds now: Python (with its code), nothing, or something else.</summary>
    private static (bool IsPython, bool IsEmpty, string Code, PythonOutput Output, string Formula) ReadCellContent(DispatchObject range)
    {
        var formula = range.TryGetString("Formula2", out var f2) ? f2 ?? string.Empty : range.GetString("Formula") ?? string.Empty;
        if (PythonCells.TryParse(formula, out var code, out var output))
        {
            return (true, false, code, output, formula);
        }

        // Nothing there yet: a new cell returns a Python object, as one made in Excel does.
        return (false, formula.Length == 0, string.Empty, PythonOutput.PythonObject, formula);
    }

    private string CheckPythonCell(string? project, string? cell)
    {
        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return PythonMutation(false, "check", project, cell, null, refusal, null, null);
            }

            if (string.IsNullOrWhiteSpace(cell))
            {
                // Nothing typed yet: offer the cell the workbook's window has selected.
                cell = SelectedCellOf(book);
            }

            var (sheet, range, fullName, cellRefusal) = ResolvePythonCell(book, display!, cell);
            using (sheet)
            using (range)
            {
                if (range is null)
                {
                    return PythonMutation(false, "check", display, cell, null, cellRefusal, null, null);
                }

                var (isPython, isEmpty, _, _, _) = ReadCellContent(range);
                if (!isPython && !isEmpty)
                {
                    return PythonMutation(false, "check", display, fullName, null,
                        $"{fullName} already holds something else. Python goes into an empty cell, so nothing there is overwritten.", false, null);
                }

                return PythonMutation(true, "check", display, fullName, null, null, isEmpty, null);
            }
        }
    }

    /// <summary>The cell selected in a workbook's first window, as Sheet!A1, or null.</summary>
    private static string? SelectedCellOf(DispatchObject book)
    {
        try
        {
            using var windows = book.GetObject("Windows");
            using var window = windows?.GetItem(1);
            using var active = window?.GetObject("ActiveCell");
            using var parent = active?.GetObject("Worksheet");
            var sheetName = parent?.GetString("Name");
            if (active is null || sheetName is null)
            {
                return null;
            }

            return PythonCells.FullName(sheetName, PythonCells.Address(active.GetInt32("Row"), active.GetInt32("Column")));
        }
        catch
        {
            return null;
        }
    }

    private string OpenPythonCell(string? project, string? cell, bool allowEmpty)
    {
        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return PythonMutation(false, "open", project, cell, null, refusal, null, null);
            }

            var (sheet, range, fullName, cellRefusal) = ResolvePythonCell(book, display!, cell);
            using (sheet)
            using (range)
            {
                if (range is null)
                {
                    return PythonMutation(false, "open", display, cell, null, cellRefusal, null, null);
                }

                var (isPython, isEmpty, _, _, _) = ReadCellContent(range);
                if (!isPython && !(allowEmpty && isEmpty))
                {
                    CloseNameTab(fullName, display, PythonFace);
                    return PythonMutation(false, "open", display, fullName, null, $"{fullName} no longer holds Python.", null, null);
                }

                OpenOrActivateNameTab(fullName, projectId!, PythonFace);
                return PythonMutation(true, "open", display, fullName, null, null, isEmpty, null);
            }
        }
    }

    private string WritePythonCell(string? project, string? cell, PythonWriteBody write)
    {
        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return PythonMutation(false, "update", project, cell, null, refusal, null, null);
            }

            var (sheet, range, fullName, cellRefusal) = ResolvePythonCell(book, display!, cell);
            using (sheet)
            using (range)
            {
                if (range is null)
                {
                    return PythonMutation(false, "update", display, cell, null, cellRefusal, null, null);
                }

                var (isPython, isEmpty, oldCode, oldOutput, oldFormula) = ReadCellContent(range);
                if (!isPython && !isEmpty)
                {
                    // The one rule that keeps a user's data safe: never write over what is not Python.
                    return PythonMutation(false, "update", display, fullName, null,
                        $"{fullName} holds something other than Python now, so the code was not written over it.", null, ReadWorkbookPython(book, projectId!, display!));
                }

                var output = write.Output switch
                {
                    0 => PythonOutput.ExcelValue,
                    1 => PythonOutput.PythonObject,
                    _ => oldOutput,
                };
                var formula = PythonCells.ToFormula(write.Code ?? oldCode, output);
                if (formula is null)
                {
                    return PythonMutation(false, "update", display, fullName, null,
                        $"There is no code to put in {fullName}. To empty the cell, use Clear Cell.", null, null);
                }

                if (formula.Length > PythonCells.MaxFormulaLength)
                {
                    // Excel's own refusal says "insufficient memory", which sends nobody the right way.
                    return PythonMutation(false, "update", display, fullName, null,
                        $"The code is too long for one cell: Excel takes a formula of at most {PythonCells.MaxFormulaLength:N0} characters, and this one comes to {formula.Length:N0} (quotes count twice). "
                        + "Move part of it into a Python cell that runs earlier; its names carry over to the cells after it.",
                        null, null);
                }

                if (isPython && string.Equals(formula, PythonCells.ToFormula(oldCode, oldOutput), StringComparison.Ordinal))
                {
                    return PythonMutation(true, "update", display, fullName, $"{fullName} already says that.", null, null, ReadWorkbookPython(book, projectId!, display!));
                }

                try
                {
                    range.SetString("Formula2", formula);
                }
                catch (Exception ex)
                {
                    Log.Info($"python: {display} {fullName} refused ({formula.Length} characters): {ex.Message}");
                    var why = ex.Message.Contains("800A03EC", StringComparison.OrdinalIgnoreCase)
                        ? "Excel refused the formula without giving a reason (0x800A03EC)."
                        : ex.Message;
                    return PythonMutation(false, "update", display, fullName, null, $"Excel did not take the code for {fullName}: {why}", null, ReadWorkbookPython(book, projectId!, display!));
                }

                var changed = !isPython ? "made" : write.Code is not null && !string.Equals(PythonCells.Normalize(write.Code), oldCode, StringComparison.Ordinal) ? "code" : "output";
                Log.Info($"python: {display} {fullName} -> {changed} ({formula.Length} characters, was {(isPython ? "Python" : oldFormula.Length == 0 ? "empty" : "other")})");
                var detail = changed switch
                {
                    "made" => $"Wrote Python into {fullName}.",
                    "output" => $"{fullName} now returns {(output == PythonOutput.ExcelValue ? "Excel values" : "a Python object")}.",
                    _ => $"Applied {fullName} to {display}.",
                };
                return PythonMutation(true, "update", display, fullName, detail, null, null, ReadWorkbookPython(book, projectId!, display!));
            }
        }
    }

    private string ClearPythonCell(string? project, string? cell)
    {
        var (book, projectId, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return PythonMutation(false, "clear", project, cell, null, refusal, null, null);
            }

            var (sheet, range, fullName, cellRefusal) = ResolvePythonCell(book, display!, cell);
            using (sheet)
            using (range)
            {
                if (range is null)
                {
                    return PythonMutation(false, "clear", display, cell, null, cellRefusal, null, null);
                }

                var (isPython, isEmpty, _, _, _) = ReadCellContent(range);
                if (!isPython)
                {
                    CloseNameTab(fullName, display, PythonFace);
                    return PythonMutation(!isEmpty ? false : true, "clear", display, fullName,
                        isEmpty ? $"{fullName} is already empty." : null,
                        isEmpty ? null : $"{fullName} holds something other than Python now, so it was left as it is.",
                        null, ReadWorkbookPython(book, projectId!, display!));
                }

                try
                {
                    range.Invoke("ClearContents");
                }
                catch (Exception ex)
                {
                    return PythonMutation(false, "clear", display, fullName, null, $"Excel did not clear {fullName}: {ex.Message}", null, null);
                }

                Log.Info($"python: {display} {fullName} cleared");
                CloseNameTab(fullName, display, PythonFace);
                return PythonMutation(true, "clear", display, fullName, $"Cleared {fullName}.", null, null, ReadWorkbookPython(book, projectId!, display!));
            }
        }
    }

    /// <summary>
    /// What one cell shows now, and nothing else: the page asks this every second or two while a
    /// cell it wrote shows #BUSY!, which must not cost a scan of the whole workbook each time.
    /// </summary>
    private string PeekPythonCell(string? project, string? cell)
    {
        var (book, _, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return PythonMutation(false, "peek", project, cell, null, refusal, null, null);
            }

            var (sheet, range, fullName, cellRefusal) = ResolvePythonCell(book, display!, cell);
            using (sheet)
            using (range)
            {
                if (range is null)
                {
                    return PythonMutation(false, "peek", display, cell, null, cellRefusal, null, null);
                }

                var shown = range.TryGetString("Text", out var text) ? text : null;
                return PythonMutation(true, "peek", display, fullName, null, null, null, null, shown);
            }
        }
    }

    /// <summary>Takes Excel to the cell: its workbook and sheet in front, the cell selected.</summary>
    private string ShowPythonCell(string? project, string? cell)
    {
        var (book, _, display, refusal) = ResolveNamesWorkbook(project);
        using (book)
        {
            if (book is null)
            {
                return PythonMutation(false, "show", project, cell, null, refusal, null, null);
            }

            var (sheet, range, fullName, cellRefusal) = ResolvePythonCell(book, display!, cell);
            using (sheet)
            using (range)
            {
                if (range is null)
                {
                    return PythonMutation(false, "show", display, cell, null, cellRefusal, null, null);
                }

                try
                {
                    using var app = book.GetObject("Application");
                    if (app is null)
                    {
                        return PythonMutation(false, "show", display, fullName, null, "Excel could not be reached.", null, null);
                    }

                    app.InvokeWithObject("Goto", range);
                    if (app.TryGetInt32("Hwnd", out var hwnd) && hwnd != 0)
                    {
                        Win32.SetForegroundWindow(hwnd);
                    }
                }
                catch (Exception ex)
                {
                    return PythonMutation(false, "show", display, fullName, null, $"Excel could not go to {fullName}: {ex.Message}", null, null);
                }

                return PythonMutation(true, "show", display, fullName, $"Showing {fullName} in Excel.", null, null, null);
            }
        }
    }

    private static string PythonMutation(
        bool ok,
        string action,
        string? project,
        string? cell,
        string? detail,
        string? refusal,
        bool? empty,
        PythonWorkbookReply? workbook,
        string? shown = null) =>
        JsonSerializer.Serialize(
            new PythonMutationReply(ok, "python." + action, project, cell, detail, refusal, empty, workbook, shown),
            PythonJsonContext.Default.PythonMutationReply);
}
