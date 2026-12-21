using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Dax;

/// <summary>A column of a Data Model table.</summary>
/// <param name="DataType">As Power Pivot names it: Whole Number, Text, Date...</param>
public sealed record DaxColumnReply(string Name, string DataType);

/// <summary>A table of a workbook's Data Model.</summary>
/// <param name="Rows">How many rows it holds, when Excel says.</param>
public sealed record DaxTableReply(string Name, long? Rows, DaxColumnReply[] Columns);

/// <summary>A measure: a named DAX formula on one of the model's tables.</summary>
/// <param name="FullName">The tab's name for it: the measure's name in brackets, [Total Sales].</param>
/// <param name="Table">The table it is kept on.</param>
/// <param name="Format">How Excel shows its values: "Decimal Number, 2 places".</param>
/// <param name="FormatKind">The same, as a word: general, decimal, whole, percentage, currency, scientific, date, boolean.</param>
/// <param name="Hash">What the formula was when read, for a write to check nothing changed it since.</param>
public sealed record DaxMeasureReply(
    string FullName,
    string Name,
    string Table,
    string Formula,
    string? Description,
    string? Format,
    string? FormatKind,
    int? Decimals,
    bool? Thousands,
    string Hash);

/// <summary>A relationship between two of the model's tables: many rows of From to one of To.</summary>
public sealed record DaxRelationshipReply(string FromTable, string FromColumn, string ToTable, string ToColumn, bool Active);

/// <summary>The Data Model of one open workbook.</summary>
/// <param name="HasModel">False for a workbook with nothing in its Data Model.</param>
/// <param name="Refusal">Why the model could not be read, when it could not.</param>
public sealed record DaxWorkbookReply(
    string ProjectId,
    string Display,
    bool HasModel,
    DaxTableReply[] Tables,
    DaxMeasureReply[] Measures,
    DaxRelationshipReply[] Relationships,
    string? Refusal);

/// <summary>Every open workbook's Data Model.</summary>
public sealed record DaxListReply(bool Ok, string Host, DaxWorkbookReply[] Workbooks, string? Refusal);

/// <summary>The answer to a change.</summary>
/// <param name="Line">Where in the formula Excel says the refusal is, when it says.</param>
public sealed record DaxMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Name,
    string? Detail,
    string? Refusal,
    DaxWorkbookReply? Workbook,
    int? Line = null,
    int? Column = null);

/// <summary>One parameter of a DAX function, as the engine describes it.</summary>
/// <param name="Repeatable">True for one that may be given again and again (CALCULATE's filters).</param>
public sealed record DaxParameterReply(string Name, string? Description, bool Optional, bool Repeatable);

/// <summary>A DAX function the engine knows.</summary>
/// <param name="Group">Its family: FILTER, DATETIME, MATHTRIG...</param>
public sealed record DaxFunctionReply(string Name, string? Description, string? Group, DaxParameterReply[] Parameters);

/// <summary>The DAX functions of the engine in Excel.</summary>
public sealed record DaxFunctionsReply(bool Ok, DaxFunctionReply[] Functions, string? Refusal);

/// <summary>
/// One change to a measure. Name null (or Create) makes a new one; Delete removes it; anything
/// else changes the fields given.
/// </summary>
/// <param name="Name">The measure as it is called now.</param>
/// <param name="Base">The hash its formula had when the page read it.</param>
public sealed record DaxMeasureChange(
    string? Name,
    bool? Create,
    bool? Delete,
    string? NewName,
    string? Table,
    string? Formula,
    string? Description,
    string? Base);

/// <summary>Measure changes to make in one workbook, in order.</summary>
public sealed record DaxApplyBody(DaxMeasureChange[]? Changes);

/// <summary>A query to run against a workbook's Data Model.</summary>
public sealed record DaxQueryBody(string? Query, int? MaxRows);

/// <summary>How a measure's values are to be shown.</summary>
/// <param name="Kind">general, decimal, whole, percentage, currency, scientific or boolean.</param>
public sealed record DaxFormatBody(string? Name, string? Kind, int? Decimals, bool? Thousands, string? Symbol);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(DaxListReply))]
[JsonSerializable(typeof(DaxMutationReply))]
[JsonSerializable(typeof(DaxFunctionsReply))]
[JsonSerializable(typeof(DaxApplyBody))]
[JsonSerializable(typeof(DaxQueryBody))]
[JsonSerializable(typeof(DaxFormatBody))]
internal sealed partial class DaxJsonContext : JsonSerializerContext;
