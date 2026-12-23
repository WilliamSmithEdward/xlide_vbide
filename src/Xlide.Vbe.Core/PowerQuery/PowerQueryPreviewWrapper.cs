using System.Globalization;
using System.Text;

namespace Xlide.Vbe.Core.PowerQuery;

/// <summary>One drill-down navigation hop inside a live Power Query preview.</summary>
public sealed record PreviewDrillStep(
    string Kind,
    int? Row = null,
    string? Column = null,
    string? Field = null,
    int? Index = null
);

/// <summary>
/// Prepares Power Query M expressions for safe, bounded live evaluation inside Excel's Mashup engine:
/// rewrites a top-level <c>let ... in</c> expression to preview any intermediate step, applies
/// optional drill-down hops into nested tables/records/lists, captures exact M schema types and
/// cell-level errors, caps rows and columns, and serializes the result as chunked JSON.
/// </summary>
public static class PowerQueryPreviewWrapper
{
    public const int DefaultMaxRows = 100;
    public const int MinMaxRows = 1;
    public const int MaxMaxRows = 1000;
    public const int DefaultMaxColumns = 100;
    public const int MaxMaxColumns = 200;
    public const int ChunkChars = 28000;
    public const int MaxDrillIndex = 100_000;
    private static readonly HashSet<string> Keywords =
    [
        with(StringComparer.Ordinal),
        "and",
        "as",
        "each",
        "else",
        "error",
        "false",
        "if",
        "in",
        "is",
        "let",
        "meta",
        "not",
        "null",
        "or",
        "otherwise",
        "section",
        "shared",
        "then",
        "true",
        "try",
        "type",
        "#binary",
        "#date",
        "#datetime",
        "#datetimezone",
        "#duration",
        "#infinity",
        "#nan",
        "#sections",
        "#shared",
        "#table",
        "#time"
    ];

    private enum TokKind
    {
        Word,
        QuotedIdent,
        String,
        Symbol
    }

    private readonly record struct Tok(TokKind Kind, string Text, string? Unquoted, int Start, int End);

    /// <summary>
    /// Formats a Power Query identifier, wrapping it in <c>#"..."</c> whenever required by M syntax.
    /// </summary>
    public static string FormatMIdentifier(string name)
    {
        ArgumentNullException.ThrowIfNull(name);

        if (IsPlainMIdentifier(name))
        {
            return name;
        }

        return "#" + EscapeMString(name);
    }

    /// <summary>
    /// Rewrites a top-level <c>let ... in ...</c> M formula so it evaluates and returns
    /// <paramref name="stepName"/> instead of the final <c>in</c> expression.
    /// </summary>
    private static bool IsRecordLiteralOpen(List<Tok> tokens, int openIdx)
    {
        var paren = 0;
        var bracket = 0;
        var brace = 0;

        for (var j = openIdx + 1; j < tokens.Count; j++)
        {
            var tok = tokens[j];

            if (tok.Kind != TokKind.Symbol)
            {
                continue;
            }

            switch (tok.Text)
            {
                case "(":
                    paren++;
                    break;

                case ")":
                    if (paren > 0) paren--;

                    break;

                case "[":
                    bracket++;
                    break;

                case "]":
                    if (paren == 0 && bracket == 0 && brace == 0)
                    {
                        return false;
                    }

                    if (bracket > 0) bracket--;

                    break;

                case "{":
                    brace++;
                    break;

                case "}":
                    if (brace > 0) brace--;

                    break;

                case "=" when paren == 0 && bracket == 0 && brace == 0:
                    return true;
            }
        }

        return false;
    }

    public static bool TryRewriteForStep(string formula, string stepName, out string rewritten, out string? error)
    {
        rewritten = formula;
        error = null;

        if (string.IsNullOrWhiteSpace(formula))
        {
            error = "Formula is empty.";
            return false;
        }

        var tokens = Tokenize(formula);
        return TryRewriteForStepCore(formula, tokens, stepName, out rewritten, out error);
    }

    private static bool TryRewriteForStepCore(
        string formula,
        List<Tok> tokens,
        string? stepName,
        out string rewritten,
        out string? error
    )
    {
        rewritten = formula;
        error = null;

        if (tokens.Count == 0)
        {
            error = "Formula contains no M tokens.";
            return false;
        }

        // Skip optional leading metadata record: [Key = Val] let ...
        var i = 0;

        if (tokens[i].Kind == TokKind.Symbol && tokens[i].Text == "[")
        {
            i = SkipBalanced(tokens, i, "[", "]");
        }

        if (i < tokens.Count && tokens[i].Kind == TokKind.Word && tokens[i].Text == "section")
        {
            error = "Power Query 'section' documents cannot be evaluated as a single expression.";
            return false;
        }

        if (string.IsNullOrWhiteSpace(stepName))
        {
            return true;
        }

        var target = stepName;
        var targetTrimmed = stepName.Trim();

        if (i >= tokens.Count || tokens[i].Kind != TokKind.Word || tokens[i].Text != "let")
        {
            error =
                $"Formula does not begin with a top-level 'let' block, so step '{targetTrimmed}' cannot be isolated.";
            return false;
        }

        var parenDepth = 0;
        var bracketDepth = 0;
        var braceDepth = 0;
        var letDepth = 1;
        var expectStep = true;
        var steps = new List<(string Name, string RawIdent)>();
        var inTokenIndex = -1;
        // Track whether each open `[` is a field selector (`[let]`, `[in]`) or a record literal
        // (`[let = 1, x = let y = 2 in y]`), so `let`/`in` inside field selectors or record keys
        // do not corrupt `letDepth`.
        var bracketStack = new Stack<(bool IsRecord, bool InRecordKey, int ParenDepth, int BraceDepth)>();

        for (var idx = i + 1; idx < tokens.Count; idx++)
        {
            var t = tokens[idx];

            if (t.Kind == TokKind.Symbol)
            {
                switch (t.Text)
                {
                    case "(":
                        parenDepth++;
                        break;

                    case ")":
                        if (parenDepth > 0) parenDepth--;

                        break;

                    case "[":
                        {
                            var isRecord = IsRecordLiteralOpen(tokens, idx);
                            bracketStack.Push((isRecord, isRecord, parenDepth, braceDepth));
                            bracketDepth++;
                            break;
                        }

                    case "]":
                        if (bracketStack.Count > 0)
                        {
                            bracketStack.Pop();
                        }

                        if (bracketDepth > 0) bracketDepth--;

                        break;

                    case "{":
                        braceDepth++;
                        break;

                    case "}":
                        if (braceDepth > 0) braceDepth--;

                        break;

                    case "=" when bracketStack.Count > 0:
                        {
                            var top = bracketStack.Peek();

                            if (
                                top.IsRecord
                                && top.InRecordKey
                                && parenDepth == top.ParenDepth
                                && braceDepth == top.BraceDepth
                            )
                            {
                                bracketStack.Pop();
                                bracketStack.Push((true, false, top.ParenDepth, top.BraceDepth));
                            }

                            break;
                        }

                    case "," when bracketStack.Count > 0:
                        {
                            var top = bracketStack.Peek();

                            if (top.IsRecord && parenDepth == top.ParenDepth && braceDepth == top.BraceDepth)
                            {
                                bracketStack.Pop();
                                bracketStack.Push((true, true, top.ParenDepth, top.BraceDepth));
                            }

                            break;
                        }

                    case "," when letDepth == 1 && parenDepth == 0 && bracketDepth == 0 && braceDepth == 0:
                        expectStep = true;
                        break;
                }

                continue;
            }

            var ignoreKeywords = bracketStack.Count > 0
                && (!bracketStack.Peek().IsRecord || bracketStack.Peek().InRecordKey);

            if (!ignoreKeywords && t.Kind == TokKind.Word && t.Text == "let")
            {
                letDepth++;
                continue;
            }

            if (!ignoreKeywords && t.Kind == TokKind.Word && t.Text == "in")
            {
                if (letDepth == 1 && parenDepth == 0 && bracketDepth == 0 && braceDepth == 0)
                {
                    inTokenIndex = idx;
                    break;
                }

                if (letDepth > 1)
                {
                    letDepth--;
                }

                continue;
            }

            if (expectStep && letDepth == 1 && parenDepth == 0 && bracketDepth == 0 && braceDepth == 0)
            {
                if (
                    (t.Kind == TokKind.Word || t.Kind == TokKind.QuotedIdent)
                    && idx + 1 < tokens.Count
                    && tokens[idx + 1].Kind == TokKind.Symbol
                    && tokens[idx + 1].Text == "="
                )
                {
                    var name = t.Kind == TokKind.QuotedIdent ? (t.Unquoted ?? t.Text) : t.Text;
                    steps.Add((name, t.Text));
                    expectStep = false;
                }
            }
        }

        if (inTokenIndex < 0)
        {
            error = "Could not locate the matching top-level 'in' keyword for this 'let' expression.";
            return false;
        }

        string? matchedIdent = null;

        foreach (var step in steps)
        {
            if (
                string.Equals(step.Name, target, StringComparison.Ordinal)
                || string.Equals(step.RawIdent, targetTrimmed, StringComparison.Ordinal)
            )
            {
                matchedIdent = step.RawIdent;
                break;
            }
        }

        if (matchedIdent is null && !string.Equals(target, targetTrimmed, StringComparison.Ordinal))
        {
            foreach (var step in steps)
            {
                if (string.Equals(step.Name, targetTrimmed, StringComparison.Ordinal))
                {
                    matchedIdent = step.RawIdent;
                    break;
                }
            }
        }

        if (matchedIdent is null)
        {
            foreach (var step in steps)
            {
                if (
                    string.Equals(step.Name, target, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(step.Name, targetTrimmed, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(step.RawIdent, targetTrimmed, StringComparison.OrdinalIgnoreCase)
                )
                {
                    matchedIdent = step.RawIdent;
                    break;
                }
            }
        }

        if (matchedIdent is null)
        {
            var available = steps.Count == 0 ? "(none)" : string.Join(", ", steps.Select(s => s.Name));
            error = $"Step '{targetTrimmed}' was not found in the top-level 'let' block. Available steps: {available}.";
            return false;
        }

        var inTok = tokens[inTokenIndex];
        var prefix = formula[..inTok.Start].TrimEnd();
        rewritten = $"{prefix}\r\nin\r\n    {matchedIdent}";
        return true;
    }

    /// <summary>
    /// Builds a self-contained M expression that safely evaluates <paramref name="formula"/>
    /// (optionally rewritten to <paramref name="stepName"/> and navigated through <paramref name="drillPath"/>)
    /// and returns a 1-column table of UTF-8 JSON chunks (<c>[Chunk]</c>) describing the value,
    /// its M schema, sample rows, and any query-level or cell-level errors.
    /// </summary>
    public static bool TryBuildWrappedFormula(
        string formula,
        string? stepName,
        int maxRows,
        int maxColumns,
        IReadOnlyList<PreviewDrillStep>? drillPath,
        out string wrappedFormula,
        out string? error
    )
    {
        wrappedFormula = string.Empty;
        error = null;

        if (string.IsNullOrWhiteSpace(formula))
        {
            error = "Formula is empty.";
            return false;
        }

        var tokens = Tokenize(formula);

        if (!TryRewriteForStepCore(formula, tokens, stepName, out var effectiveFormula, out error))
        {
            return false;
        }

        var clampedRows = Math.Clamp(maxRows <= 0 ? DefaultMaxRows : maxRows, MinMaxRows, MaxMaxRows);
        var clampedCols = Math.Clamp(maxColumns <= 0 ? DefaultMaxColumns : maxColumns, 1, MaxMaxColumns);

        var drillBlock = BuildDrillStepsM(drillPath, out error);

        if (error is not null)
        {
            return false;
        }

        var sb = new StringBuilder(effectiveFormula.Length + 4096);
        sb.AppendLine("let");
        sb
            .Append("    __xlide_maxRows = ")
            .Append(clampedRows.ToString(CultureInfo.InvariantCulture))
            .AppendLine(",");
        sb
            .Append("    __xlide_maxCols = ")
            .Append(clampedCols.ToString(CultureInfo.InvariantCulture))
            .AppendLine(",");
        sb.AppendLine("    __xlide_maxTextLen = 2000,");
        sb.AppendLine(
            """
    __xlide_typeLabel = (t as type) as text =>
        if t = type any then "any"
        else if t = type text then "text"
        else if t = type nullable text then "nullable text"
        else if t = type number then "number"
        else if t = type nullable number then "nullable number"
        else if t = Int64.Type then "Int64.Type"
        else if t = Currency.Type then "Currency.Type"
        else if t = Percentage.Type then "Percentage.Type"
        else if t = type logical then "logical"
        else if t = type nullable logical then "nullable logical"
        else if t = type date then "date"
        else if t = type nullable date then "nullable date"
        else if t = type datetime then "datetime"
        else if t = type nullable datetime then "nullable datetime"
        else if t = type datetimezone then "datetimezone"
        else if t = type time then "time"
        else if t = type duration then "duration"
        else if t = type binary then "binary"
        else if Type.Is(t, type table) then "table"
        else if Type.Is(t, type record) then "record"
        else if Type.Is(t, type list) then "list"
        else if Type.Is(t, type function) then "function"
        else "any",
    __xlide_valType = (v as any) as text =>
        if v = null then "null"
        else if v is table then "table"
        else if v is record then "record"
        else if v is list then "list"
        else if v is function then "function"
        else if v is binary then "binary"
        else if v is date then "date"
        else if v is datetime then "datetime"
        else if v is datetimezone then "datetimezone"
        else if v is time then "time"
        else if v is duration then "duration"
        else if v is number then "number"
        else if v is text then "text"
        else if v is logical then "logical"
        else if v is type then "type"
        else "any",
    __xlide_fmtVal = (v as any) as any =>
        if v = null then null
        else if v is number then
            if Number.IsNaN(v) then [ __xlide = "specialNumber", text = "NaN" ]
            else if v = Number.PositiveInfinity then [ __xlide = "specialNumber", text = "Infinity" ]
            else if v = Number.NegativeInfinity then [ __xlide = "specialNumber", text = "-Infinity" ]
            else v
        else if v is text then
            if Text.Length(v) > __xlide_maxTextLen then Text.Start(v, __xlide_maxTextLen) & "..." else v
        else if v is logical then v
        else if v is date then [ __xlide = "date", text = try Date.ToText(v, "yyyy-MM-dd", "en-US") otherwise Text.From(v) ]
        else if v is datetime then [ __xlide = "datetime", text = try DateTime.ToText(v, "yyyy-MM-ddTHH:mm:ss.fff", "en-US") otherwise Text.From(v) ]
        else if v is datetimezone then [ __xlide = "datetimezone", text = try DateTimeZone.ToText(v, "yyyy-MM-ddTHH:mm:ss.fffzzz", "en-US") otherwise Text.From(v) ]
        else if v is time then [ __xlide = "time", text = try Time.ToText(v, "HH:mm:ss.fff", "en-US") otherwise Text.From(v) ]
        else if v is duration then [ __xlide = "duration", text = try Duration.ToText(v) otherwise Text.From(v) ]
        else if v is binary then [ __xlide = "binary", bytes = null ]
        else if v is table then
            let
                __cols = try Table.ColumnNames(v) otherwise {}
            in
                [ __xlide = "table", cols = List.Count(__cols) ]
        else if v is record then
            let
                __f = try Record.FieldNames(v) otherwise {}
            in
                [ __xlide = "record", fields = List.Count(__f) ]
        else if v is list then
            let
                __c = try List.Count(List.FirstN(v, 101)) otherwise -1
            in
                if __c < 0 then [ __xlide = "list", count = 0, hasMore = false ]
                else [ __xlide = "list", count = if __c > 100 then 100 else __c, hasMore = __c > 100 ]
        else if v is function then [ __xlide = "function" ]
        else if v is type then [ __xlide = "type", text = __xlide_typeLabel(v) ]
        else try Text.From(v) otherwise "(value)",
    __xlide_fmtDetail = (d as any) as nullable text =>
        if d = null then null
        else try Text.From(d) otherwise (try Text.FromBinary(Json.FromValue(d)) otherwise null),
    __xlide_fmtErr = (e as record) as record =>
        [
            __xlide = "error",
            reason = try Text.From(e[Reason]) otherwise "Error",
            message = try Text.From(e[Message]) otherwise "Evaluation error",
            detail = __xlide_fmtDetail(try e[Detail] otherwise null)
        ],
    __xlide_fmtSafe = (v as any) as any =>
        let
            __ft = try __xlide_fmtVal(v)
        in
            if __ft[HasError] then __xlide_fmtErr(__ft[Error])
            else __ft[Value],
    __xlide_eval = try (
"""
        );
        sb.AppendLine(effectiveFormula);
        sb.AppendLine("    ),");
        sb.AppendLine(drillBlock);
        sb.AppendLine(
            """
    __xlide_payloadTry = try (
        if __xlide_drilled[HasError] then
            [
                kind = "error",
                error = [
                    reason = try Text.From(__xlide_drilled[Error][Reason]) otherwise "Error",
                    message = try Text.From(__xlide_drilled[Error][Message]) otherwise "Evaluation error",
                    detail = __xlide_fmtDetail(try __xlide_drilled[Error][Detail] otherwise null)
                ]
            ]
        else
            let
                __v = __xlide_drilled[Value]
            in
                if __v is table then
                    let
                        __allColNames = Table.ColumnNames(__v),
                        __totalCols = List.Count(__allColNames),
                        __truncatedCols = __totalCols > __xlide_maxCols,
                        __visibleColNames = if __truncatedCols then List.FirstN(__allColNames, __xlide_maxCols) else __allColNames,
                        __projected = if __truncatedCols then Table.SelectColumns(__v, __visibleColNames) else __v,
                        __buffered = Table.Buffer(Table.FirstN(__projected, __xlide_maxRows + 1)),
                        __allRows = Table.ToRows(__buffered),
                        __truncated = List.Count(__allRows) > __xlide_maxRows,
                        __rowsRaw = if __truncated then List.FirstN(__allRows, __xlide_maxRows) else __allRows,
                        __schemaTbl =
                            if not __truncatedCols then
                                (try Table.Schema(__buffered) otherwise null)
                            else
                                (try Table.Schema(Table.FirstN(__v, 0)) otherwise (try Table.Schema(__buffered) otherwise null)),
                        __schemaCols =
                            if __schemaTbl <> null then
                                List.Transform(
                                    Table.ToRecords(__schemaTbl),
                                    each [
                                        name = _[Name],
                                        typeName = try Text.From(_[TypeName]) otherwise "Any.Type",
                                        kind = try Text.From(_[Kind]) otherwise "any",
                                        nullable = try _[IsNullable] otherwise true
                                    ]
                                )
                            else
                                List.Transform(
                                    __allColNames,
                                    each [ name = _, typeName = "Any.Type", kind = "any", nullable = true ]
                                ),
                        __colCount = List.Count(__visibleColNames),
                        __safeRows = List.Transform(
                            __rowsRaw,
                            (rowList) =>
                                if __colCount = 0 then {}
                                else List.Transform(
                                    {0 .. __colCount - 1},
                                    (ci) =>
                                        let
                                            __cellTry = try rowList{ci}
                                        in
                                            if __cellTry[HasError] then __xlide_fmtErr(__cellTry[Error])
                                            else __xlide_fmtSafe(__cellTry[Value])
                                )
                        )
                    in
                        [
                            kind = "table",
                            columns = __schemaCols,
                            visibleColumns = __colCount,
                            totalColumns = __totalCols,
                            truncatedColumns = __truncatedCols,
                            rows = __safeRows,
                            truncated = __truncated
                        ]
                else if __v is record then
                    let
                        __fnamesAll = Record.FieldNames(__v),
                        __totalFields = List.Count(__fnamesAll),
                        __truncated = __totalFields > __xlide_maxRows,
                        __fnames = if __truncated then List.FirstN(__fnamesAll, __xlide_maxRows) else __fnamesAll,
                        __fields = List.Transform(
                            __fnames,
                            (fn) =>
                                let
                                    __r = try Record.Field(__v, fn)
                                in
                                    if __r[HasError] then
                                        [ name = fn, typeName = "error", value = __xlide_fmtErr(__r[Error]) ]
                                    else
                                        [ name = fn, typeName = __xlide_valType(__r[Value]), value = __xlide_fmtSafe(__r[Value]) ]
                        )
                    in
                        [
                            kind = "record",
                            fields = __fields,
                            totalRows = __totalFields,
                            truncated = __truncated
                        ]
                else if __v is list then
                    let
                        __itemsAll = List.FirstN(__v, __xlide_maxRows + 1),
                        __truncated = List.Count(__itemsAll) > __xlide_maxRows,
                        __itemsRaw = if __truncated then List.FirstN(__itemsAll, __xlide_maxRows) else __itemsAll,
                        __itemCount = List.Count(__itemsRaw),
                        __items =
                            if __itemCount = 0 then {}
                            else List.Transform(
                                {0 .. __itemCount - 1},
                                (idx) =>
                                    let
                                        __r = try __itemsRaw{idx}
                                    in
                                        if __r[HasError] then
                                            [ index = idx, typeName = "error", value = __xlide_fmtErr(__r[Error]) ]
                                        else
                                            [ index = idx, typeName = __xlide_valType(__r[Value]), value = __xlide_fmtSafe(__r[Value]) ]
                            )
                    in
                        [
                            kind = "list",
                            items = __items,
                            truncated = __truncated
                        ]
                else if __v is function then
                    let
                        __ft = Value.Type(__v),
                        __meta = try Value.Metadata(__ft) otherwise [],
                        __params = try Type.FunctionParameters(__ft) otherwise [],
                        __reqCount = try Type.FunctionRequiredParameters(__ft) otherwise 0,
                        __retType = try __xlide_typeLabel(Type.FunctionReturn(__ft)) otherwise "any",
                        __paramNames = Record.FieldNames(__params),
                        __paramCount = List.Count(__paramNames),
                        __paramList =
                            if __paramCount = 0 then {}
                            else List.Transform(
                                {0 .. __paramCount - 1},
                                (i) =>
                                    let
                                        __pn = __paramNames{i},
                                        __pt = Record.Field(__params, __pn)
                                    in
                                        [
                                            name = __pn,
                                            optional = i >= __reqCount,
                                            typeName = __xlide_typeLabel(__pt)
                                        ]
                            )
                    in
                        [
                            kind = "function",
                            returnType = __retType,
                            parameters = __paramList,
                            documentation = [
                                name = try Text.From(__meta[Documentation.Name]) otherwise null,
                                description = try Text.From(__meta[Documentation.LongDescription]) otherwise (try Text.From(__meta[Documentation.Description]) otherwise null)
                            ]
                        ]
                else if __v is binary then
                    [
                        kind = "binary",
                        byteLength = try Binary.Length(__v) otherwise 0
                    ]
                else
                    [
                        kind = "scalar",
                        typeName = __xlide_valType(__v),
                        value = __xlide_fmtVal(__v)
                    ]
    ),
    __xlide_payload =
        if __xlide_payloadTry[HasError] then
            [
                kind = "error",
                error = [
                    reason = try Text.From(__xlide_payloadTry[Error][Reason]) otherwise "Error",
                    message = try Text.From(__xlide_payloadTry[Error][Message]) otherwise "Evaluation error",
                    detail = __xlide_fmtDetail(try __xlide_payloadTry[Error][Detail] otherwise null)
                ]
            ]
        else
            __xlide_payloadTry[Value],
    __xlide_json = Text.FromBinary(Json.FromValue(__xlide_payload)),
"""
        );
        sb.Append("    __xlide_chunks = Splitter.SplitTextByRepeatedLengths(");
        sb.Append(ChunkChars.ToString(CultureInfo.InvariantCulture));
        sb.AppendLine(")(__xlide_json),");
        sb.AppendLine(
            """
    __xlide_out = #table(type table [Chunk = text], List.Transform(__xlide_chunks, each {_}))
in
    __xlide_out
"""
        );

        wrappedFormula = sb.ToString();
        return true;
    }

    private static string BuildDrillStepsM(IReadOnlyList<PreviewDrillStep>? drillPath, out string? error)
    {
        error = null;

        if (drillPath is null || drillPath.Count == 0)
        {
            return "    __xlide_drilled = __xlide_eval,";
        }

        if (drillPath.Count > 16)
        {
            error = "Drill path exceeds maximum depth of 16.";
            return string.Empty;
        }

        var sb = new StringBuilder();
        sb.AppendLine("    __xlide_d0 = __xlide_eval,");

        for (var i = 0; i < drillPath.Count; i++)
        {
            var hop = drillPath[i];
            var prev = $"__xlide_d{i}";
            var next = $"__xlide_d{i + 1}";
            var kind = (hop.Kind ?? string.Empty)
                .Trim()
                .ToLowerInvariant();
            string stepExpr;

            switch (kind)
            {
                case "cell":
                    {
                        if (
                            hop.Row is null
                                || hop.Row < 0
                                || hop.Row > MaxDrillIndex
                                || string.IsNullOrEmpty(hop.Column)
                        )
                        {
                            error = $"Drill hop {i} ('cell') requires row in [0, {MaxDrillIndex}] and a column name.";
                            return string.Empty;
                        }

                        var rowIdx = hop.Row.Value.ToString(CultureInfo.InvariantCulture);
                        var colLit = EscapeMString(hop.Column);
                        stepExpr = $"Record.Field(Table.FirstN({prev}[Value], {rowIdx} + 1){{{rowIdx}}}, {colLit})";
                        break;
                    }

                case "field":
                    {
                        if (string.IsNullOrEmpty(hop.Field))
                        {
                            error = $"Drill hop {i} ('field') requires field name.";
                            return string.Empty;
                        }

                        stepExpr = $"Record.Field({prev}[Value], {EscapeMString(hop.Field)})";
                        break;
                    }

                case "item":
                    {
                        if (hop.Index is null || hop.Index < 0 || hop.Index > MaxDrillIndex)
                        {
                            error = $"Drill hop {i} ('item') requires index in [0, {MaxDrillIndex}].";
                            return string.Empty;
                        }

                        var idx = hop.Index.Value.ToString(CultureInfo.InvariantCulture);
                        stepExpr = $"({prev}[Value]){{{idx}}}";
                        break;
                    }

                default:
                    error = $"Unknown drill hop kind '{hop.Kind}'. Expected cell, field, or item.";
                    return string.Empty;
            }

            sb
                .Append("    ")
                .Append(next)
                .Append(" = if ")
                .Append(prev)
                .Append("[HasError] then ")
                .Append(prev)
                .Append(" else try (")
                .Append(stepExpr)
                .AppendLine("),");
        }

        sb
            .Append("    __xlide_drilled = __xlide_d")
            .Append(drillPath.Count.ToString(CultureInfo.InvariantCulture))
            .Append(',');
        return sb.ToString();
    }

    private static string EscapeMString(string text)
    {
        var sb = new StringBuilder(text.Length + 4);
        sb.Append('"');

        for (var i = 0; i < text.Length; i++)
        {
            var ch = text[i];

            switch (ch)
            {
                case '"':
                    sb.Append("\"\"");
                    break;

                case '\r':
                    sb.Append("#(cr)");
                    break;

                case '\n':
                    sb.Append("#(lf)");
                    break;

                case '\t':
                    sb.Append("#(tab)");
                    break;

                case '\0':
                    sb.Append("#(0000)");
                    break;

                case '\u0085':
                    sb.Append("#(0085)");
                    break;

                case '\u2028':
                    sb.Append("#(2028)");
                    break;

                case '\u2029':
                    sb.Append("#(2029)");
                    break;

                case '#' when i + 1 < text.Length && text[i + 1] == '(':
                    sb.Append("#(#)");
                    break;

                default:
                    sb.Append(ch);
                    break;
            }
        }

        sb.Append('"');
        return sb.ToString();
    }

    private static bool IsPlainMIdentifier(string name)
    {
        if (string.IsNullOrEmpty(name) || Keywords.Contains(name))
        {
            return false;
        }

        var segments = name.Split('.');

        foreach (var seg in segments)
        {
            if (seg.Length == 0 || Keywords.Contains(seg))
            {
                return false;
            }

            if (!(char.IsLetter(seg[0]) || seg[0] == '_'))
            {
                return false;
            }

            for (var i = 1; i < seg.Length; i++)
            {
                if (!(char.IsLetterOrDigit(seg[i]) || seg[i] == '_'))
                {
                    return false;
                }
            }
        }

        return true;
    }

    private static int SkipBalanced(List<Tok> tokens, int openIdx, string openSym, string closeSym)
    {
        var depth = 0;

        for (var i = openIdx; i < tokens.Count; i++)
        {
            if (tokens[i].Kind == TokKind.Symbol)
            {
                if (tokens[i].Text == openSym)
                {
                    depth++;
                }

                else if (tokens[i].Text == closeSym)
                {
                    depth--;

                    if (depth == 0)
                    {
                        return i + 1;
                    }
                }
            }
        }

        return tokens.Count;
    }

    private static List<Tok> Tokenize(string src)
    {
        var tokens = new List<Tok>();
        var i = 0;
        var len = src.Length;

        while (i < len)
        {
            var ch = src[i];

            if (char.IsWhiteSpace(ch))
            {
                i++;
                continue;
            }

            // Line comment
            if (ch == '/' && i + 1 < len && src[i + 1] == '/')
            {
                i += 2;

                while (i < len && src[i] != '\n' && src[i] != '\r')
                {
                    i++;
                }

                continue;
            }

            // Block comment
            if (ch == '/' && i + 1 < len && src[i + 1] == '*')
            {
                i += 2;

                while (i + 1 < len && !(src[i] == '*' && src[i + 1] == '/'))
                {
                    i++;
                }

                i = Math.Min(len, i + 2);
                continue;
            }

            // Quoted identifier #"..."
            if (ch == '#' && i + 1 < len && src[i + 1] == '"')
            {
                var start = i;
                i += 2;
                var inner = new StringBuilder();

                while (i < len)
                {
                    if (src[i] == '"')
                    {
                        if (i + 1 < len && src[i + 1] == '"')
                        {
                            inner.Append('"');
                            i += 2;
                            continue;
                        }

                        i++;
                        break;
                    }

                    if (src[i] == '#' && TryAppendMCharacterEscape(src, i, inner, out var afterEscape))
                    {
                        i = afterEscape;
                        continue;
                    }

                    inner.Append(src[i]);
                    i++;
                }

                tokens.Add(new Tok(TokKind.QuotedIdent, src[start..i], inner.ToString(), start, i));
                continue;
            }

            // String literal "..."
            if (ch == '"')
            {
                var start = i;
                i++;

                while (i < len)
                {
                    if (src[i] == '"')
                    {
                        if (i + 1 < len && src[i + 1] == '"')
                        {
                            i += 2;
                            continue;
                        }

                        i++;
                        break;
                    }

                    i++;
                }

                tokens.Add(new Tok(TokKind.String, src[start..i], null, start, i));
                continue;
            }

            // Identifier or keyword (including #intrinsic and dotted identifiers)
            if (char.IsLetter(ch) || ch == '_' || (ch == '#' && i + 1 < len && char.IsLetter(src[i + 1])))
            {
                var start = i;
                i++;

                while (i < len)
                {
                    if (char.IsLetterOrDigit(src[i]) || src[i] == '_')
                    {
                        i++;
                    }

                    else if (src[i] == '.' && i + 1 < len && (char.IsLetter(src[i + 1]) || src[i + 1] == '_'))
                    {
                        i++;
                    }

                    else
                    {
                        break;
                    }
                }

                tokens.Add(new Tok(TokKind.Word, src[start..i], null, start, i));
                continue;
            }

            // Multi-char operators that could interfere with '=' detection
            if (ch == '=' && i + 1 < len && src[i + 1] == '>')
            {
                tokens.Add(new Tok(TokKind.Symbol, "=>", null, i, i + 2));
                i += 2;
                continue;
            }

            if ((ch == '<' || ch == '>') && i + 1 < len && (src[i + 1] == '=' || (ch == '<' && src[i + 1] == '>')))
            {
                tokens.Add(new Tok(TokKind.Symbol, src[i..(i + 2)], null, i, i + 2));
                i += 2;
                continue;
            }

            tokens.Add(new Tok(TokKind.Symbol, ch.ToString(), null, i, i + 1));
            i++;
        }

        return tokens;
    }

    private static bool TryAppendMCharacterEscape(
        ReadOnlySpan<char> src,
        int hashIndex,
        StringBuilder dest,
        out int nextIndex
    )
    {
        nextIndex = hashIndex;

        if (hashIndex + 2 >= src.Length || src[hashIndex] != '#' || src[hashIndex + 1] != '(')
        {
            return false;
        }

        var close = -1;

        for (var j = hashIndex + 2; j < src.Length; j++)
        {
            var c = src[j];

            if (c == ')')
            {
                close = j;
                break;
            }

            if (c == '"')
            {
                return false;
            }
        }

        if (close <= hashIndex + 2)
        {
            return false;
        }

        var body = src[(hashIndex + 2)..close];
        var savedLength = dest.Length;
        Span<char> utf16 = stackalloc char[2];

        while (true)
        {
            var comma = body.IndexOf(',');
            var part = comma >= 0 ? body[..comma] : body;

            if (part.IsEmpty)
            {
                dest.Length = savedLength;
                return false;
            }

            if (part.SequenceEqual("cr"))
            {
                dest.Append('\r');
            }

            else if (part.SequenceEqual("lf"))
            {
                dest.Append('\n');
            }

            else if (part.SequenceEqual("tab"))
            {
                dest.Append('\t');
            }

            else if (part.SequenceEqual("#"))
            {
                dest.Append('#');
            }

            else if (
                part.Length is 4
                    or 8
                    && IsAllHexDigits(part)
                    && uint.TryParse(part, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var scalar)
                    && Rune.TryCreate(scalar, out var rune)
            )
            {
                var written = rune.EncodeToUtf16(utf16);
                dest.Append(utf16[..written]);
            }

            else
            {
                dest.Length = savedLength;
                return false;
            }

            if (comma < 0)
            {
                break;
            }

            body = body[(comma + 1)..];
        }

        nextIndex = close + 1;
        return true;
    }

    private static bool IsAllHexDigits(ReadOnlySpan<char> span)
    {
        foreach (var c in span)
        {
            if (!char.IsAsciiHexDigit(c))
            {
                return false;
            }
        }

        return true;
    }
}
