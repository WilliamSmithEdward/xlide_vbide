using System.Text.Json;
using System.Text.Json.Serialization;

namespace Xlide.Vbe.Shim.PowerQuery;

/// <summary>One Power Query folder (QueryGroup) read from the workbook's DataMashup metadata.</summary>
public sealed record PowerQueryGroupReply(
    string Id,
    string Name,
    string Description,
    string? ParentId,
    int Order);

/// <summary>Connection and load-target summary for one Power Query.</summary>
public sealed record PowerQueryConnectionReply(
    string? Name,
    string LoadTarget,
    string[] Ranges,
    bool InModel,
    int? RecordCount,
    string? RefreshDate,
    bool RefreshWithRefreshAll,
    bool BackgroundQuery);

/// <summary>One Power Query (WorkbookQuery + DataMashup group + WorkbookConnection details).</summary>
public sealed record PowerQueryItemReply(
    string Name,
    string Formula,
    string Description,
    string? GroupId,
    int? Order,
    bool IsParameterQuery,
    string? ResultType,
    PowerQueryConnectionReply Connection);

/// <summary>Power Query inventory for one open Excel workbook.</summary>
public sealed record PowerQueryWorkbookReply(
    string ProjectId,
    string Display,
    bool Supported,
    bool FastCombine,
    PowerQueryGroupReply[] Groups,
    PowerQueryItemReply[] Queries,
    string? Refusal);

/// <summary>Top-level Power Query snapshot across one or all open Excel workbooks.</summary>
public sealed record PowerQueryListReply(
    bool Ok,
    bool Supported,
    string Host,
    int Stamp,
    PowerQueryWorkbookReply[] Workbooks,
    string? Refusal);

/// <summary>Single-query inspection reply from action=get, optionally enriched with M analysis and lineage.</summary>
public sealed record PowerQueryGetReply(
    bool Ok,
    string? Project,
    string? ProjectId,
    PowerQueryItemReply? Query,
    PowerQueryGroupReply? Group,
    JsonElement? Analysis,
    JsonElement? Lineage,
    string? Refusal);

/// <summary>Reply from any Power Query mutation or action (create, update, delete, refresh, open, load).</summary>
public sealed record PowerQueryMutationReply(
    bool Ok,
    string Action,
    string? Project,
    string? QueryName,
    string? NewName,
    int UpdatedReferences,
    string? Detail,
    string? Refusal,
    PowerQueryListReply? State,
    int? RemovedTables = null);

/// <summary>Optional formula update applied to a dependent query during a safe rename.</summary>
public sealed record PowerQueryRelatedUpdate(
    string Name,
    string Formula);

/// <summary>One drill-down hop for nested table/record/list live preview.</summary>
public sealed record PowerQueryDrillStepInput(
    string Kind,
    int? Row = null,
    string? Column = null,
    string? Field = null,
    int? Index = null);

/// <summary>JSON request body for Power Query write and preview actions.</summary>
public sealed record PowerQueryWriteBody(
    string? Name,
    string? NewName,
    string? Formula,
    string? Description,
    bool? DeleteConnection,
    bool? RewriteReferences,
    PowerQueryRelatedUpdate[]? RelatedUpdates,
    string? Target = null,
    string? Sheet = null,
    string? Cell = null,
    string? TableName = null,
    string? Step = null,
    int? MaxRows = null,
    int? MaxColumns = null,
    string? Mode = null,
    PowerQueryDrillStepInput[]? DrillPath = null,
    bool? FastCombine = null);

/// <summary>Lightweight (name, formula) pair passed into the page-side M lineage and reference engine.</summary>
public sealed record PowerQueryFormulaInput(
    string Name,
    string Formula);

/// <summary>Column schema entry in a Power Query live data preview.</summary>
public sealed record PowerQueryPreviewColumn(
    string Name,
    string TypeName,
    string Kind,
    bool Nullable);

/// <summary>Structured Power Query evaluation error in a live data preview.</summary>
public sealed record PowerQueryPreviewError(
    string Reason,
    string Message,
    string? Detail);

/// <summary>Reply from action=preview (Tier 1 worksheet/dataModel read or Tier 2 live Mashup evaluation).</summary>
public sealed record PowerQueryPreviewReply(
    bool Ok,
    string? Project,
    string? ProjectId,
    string? QueryName,
    string? Step,
    string Source,
    string Kind,
    long ElapsedMs,
    bool Draft,
    bool Truncated,
    int? TotalRows,
    int? VisibleColumns,
    int? TotalColumns,
    bool? TruncatedColumns,
    string? SheetRange,
    PowerQueryPreviewColumn[]? Columns,
    JsonElement? Rows,
    JsonElement? Fields,
    JsonElement? Items,
    JsonElement? Value,
    string? ValueTypeName,
    JsonElement? FunctionInfo,
    long? ByteLength,
    PowerQueryPreviewError? EvaluationError,
    string? Refusal);

[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    PropertyNameCaseInsensitive = true,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(PowerQueryGroupReply))]
[JsonSerializable(typeof(PowerQueryConnectionReply))]
[JsonSerializable(typeof(PowerQueryItemReply))]
[JsonSerializable(typeof(PowerQueryWorkbookReply))]
[JsonSerializable(typeof(PowerQueryListReply))]
[JsonSerializable(typeof(PowerQueryGetReply))]
[JsonSerializable(typeof(PowerQueryMutationReply))]
[JsonSerializable(typeof(PowerQueryRelatedUpdate))]
[JsonSerializable(typeof(PowerQueryRelatedUpdate[]))]
[JsonSerializable(typeof(PowerQueryDrillStepInput))]
[JsonSerializable(typeof(PowerQueryDrillStepInput[]))]
[JsonSerializable(typeof(PowerQueryWriteBody))]
[JsonSerializable(typeof(PowerQueryFormulaInput))]
[JsonSerializable(typeof(PowerQueryFormulaInput[]))]
[JsonSerializable(typeof(PowerQueryPreviewColumn))]
[JsonSerializable(typeof(PowerQueryPreviewColumn[]))]
[JsonSerializable(typeof(PowerQueryPreviewError))]
[JsonSerializable(typeof(PowerQueryPreviewReply))]
[JsonSerializable(typeof(string[]))]
internal sealed partial class PowerQueryJsonContext : JsonSerializerContext;
