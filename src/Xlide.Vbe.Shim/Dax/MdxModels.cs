using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.Dax;

/// <summary>A named set of a PivotTable: an MDX set expression with a name, which the PivotTable can place on its rows or columns.</summary>
/// <param name="FullName">The tab's name for it: the set, then its PivotTable ([Top Two] @ Pivot!PT1).</param>
/// <param name="Name">As Excel names it, in brackets: [Top Two].</param>
/// <param name="Sheet">The worksheet its PivotTable is on.</param>
/// <param name="Pivot">Its PivotTable's name.</param>
/// <param name="Dynamic">True for a set evaluated again with each change to the PivotTable's filters.</param>
/// <param name="Placed">True when it is on the PivotTable's rows or columns now.</param>
/// <param name="Hash">What the formula was when read, for a write to check nothing changed it since.</param>
public sealed record MdxSetReply(
    string FullName,
    string Name,
    string Sheet,
    string Pivot,
    string Formula,
    bool Dynamic,
    string? DisplayFolder,
    bool Placed,
    string Hash);

/// <summary>A PivotTable on the workbook's Data Model.</summary>
/// <param name="Mdx">The MDX query the PivotTable runs now.</param>
public sealed record MdxPivotReply(string Sheet, string Name, string? Mdx);

/// <summary>One workbook's Data Model PivotTables, and their sets.</summary>
/// <param name="Busy">True when Excel was too busy to answer: the page asks again later.</param>
public sealed record MdxWorkbookReply(string ProjectId, string Display, bool HasModel, MdxPivotReply[] Pivots, MdxSetReply[] Sets, string? Refusal, bool? Busy = null);

/// <summary>Every open workbook's Data Model PivotTables.</summary>
public sealed record MdxListReply(bool Ok, string Host, MdxWorkbookReply[] Workbooks, string? Refusal);

/// <summary>A level of a hierarchy: [Sales].[Region].[Region].</summary>
public sealed record MdxLevelReply(string Name, string UniqueName, int Number);

/// <summary>A hierarchy of a dimension: a table's column ([Sales].[Region]), or one the model defines.</summary>
public sealed record MdxHierarchyReply(string Dimension, string Name, string UniqueName, string? Folder, MdxLevelReply[] Levels);

/// <summary>A dimension of the cube: one of the model's tables, or [Measures].</summary>
public sealed record MdxDimensionReply(string Name, string UniqueName);

/// <summary>A measure of the cube, which Excel's own hidden ones (__XL_Count...) are too.</summary>
public sealed record MdxMeasureReply(string Name, string UniqueName, bool Visible, string? Group, string? Folder);

/// <summary>The cube a workbook's Data Model shows to MDX ([Model]).</summary>
public sealed record MdxSchemaReply(
    bool Ok,
    string? Project,
    string Cube,
    MdxDimensionReply[] Dimensions,
    MdxHierarchyReply[] Hierarchies,
    MdxMeasureReply[] Measures,
    string? Refusal,
    bool? Busy = null);

/// <summary>An MDX function the engine knows. One name may come more than once, a form each.</summary>
/// <param name="Parameters">As the engine writes them: «Set»[, «Numeric Expression»].</param>
/// <param name="CalledOn">For a method or property, what it is called on: «Member» for Member.Children.</param>
public sealed record MdxFunctionReply(string Name, string? Description, string? Group, string? Parameters, string? CalledOn);

/// <summary>The MDX functions of the engine in Excel.</summary>
public sealed record MdxFunctionsReply(bool Ok, MdxFunctionReply[] Functions, string? Refusal, bool? Busy = null);

/// <summary>
/// One change to a PivotTable's set. Create makes a new one; Delete removes it; anything else
/// replaces it with the fields given (Excel's sets are written once, so a change is a new set).
/// </summary>
/// <param name="Name">The set as it is called now, in brackets.</param>
/// <param name="Base">The hash its formula had when the page read it.</param>
public sealed record MdxSetChange(
    string? Sheet,
    string? Pivot,
    string? Name,
    bool? Create,
    bool? Delete,
    string? NewName,
    string? Formula,
    bool? Dynamic,
    string? DisplayFolder,
    string? Base);

/// <summary>Set changes to make in one workbook, in order.</summary>
public sealed record MdxApplyBody(MdxSetChange[]? Changes);

/// <summary>The answer to a change.</summary>
/// <param name="Line">Where in the formula Excel says the refusal is, when it says.</param>
public sealed record MdxMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? Name,
    string? Detail,
    string? Refusal,
    MdxWorkbookReply? Workbook,
    int? Line = null,
    int? Column = null);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(MdxListReply))]
[JsonSerializable(typeof(MdxSchemaReply))]
[JsonSerializable(typeof(MdxFunctionsReply))]
[JsonSerializable(typeof(MdxApplyBody))]
[JsonSerializable(typeof(MdxMutationReply))]
internal sealed partial class MdxJsonContext : JsonSerializerContext;
