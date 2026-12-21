using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Python;

/// <summary>One Python in Excel cell, as the Python editor shows it.</summary>
/// <param name="FullName">How it is known: <c>Sheet1!B2</c>, the sheet quoted when it needs it.</param>
/// <param name="Sheet">The worksheet's name.</param>
/// <param name="Address">The cell, A1 without dollar signs.</param>
/// <param name="Code">The Python, line breaks as LF.</param>
/// <param name="Output">The PY function's second argument: 0 for Excel values, 1 for a Python object.</param>
/// <param name="Shown">What the cell shows now (Range.Text): a result, or #BUSY! while it runs.</param>
/// <param name="Order">Its place in the order Excel runs the workbook's Python cells: sheets left to right, then rows, then columns.</param>
public sealed record PythonCellReply(
    string FullName,
    string Sheet,
    string Address,
    string Code,
    int Output,
    string? Shown,
    int Order);

/// <summary>The Python cells of one open workbook.</summary>
public sealed record PythonWorkbookReply(
    string ProjectId,
    string Display,
    PythonCellReply[] Cells,
    string? Refusal);

/// <summary>Every open workbook's Python cells.</summary>
public sealed record PythonListReply(
    bool Ok,
    string Host,
    PythonWorkbookReply[] Workbooks,
    string? Refusal);

/// <summary>The outcome of a change to a Python cell, with the workbook's cells as they now stand.</summary>
/// <param name="Cell">The cell asked about, as its full name.</param>
/// <param name="Empty">For a check: the cell holds nothing yet, so new code may go there.</param>
/// <param name="Shown">For a peek: what the cell shows now.</param>
public sealed record PythonMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Cell,
    string? Detail,
    string? Refusal,
    bool? Empty,
    PythonWorkbookReply? Workbook,
    string? Shown = null);

/// <summary>What the page sends to write a Python cell. An absent field is left as it is.</summary>
public sealed record PythonWriteBody(
    string? Code,
    int? Output);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(PythonCellReply))]
[JsonSerializable(typeof(PythonWorkbookReply))]
[JsonSerializable(typeof(PythonListReply))]
[JsonSerializable(typeof(PythonMutationReply))]
[JsonSerializable(typeof(PythonWriteBody))]
internal sealed partial class PythonJsonContext : JsonSerializerContext;
