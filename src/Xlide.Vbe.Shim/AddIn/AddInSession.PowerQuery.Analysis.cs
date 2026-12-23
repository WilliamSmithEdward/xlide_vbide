using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using Xlide.Vbe.Core.PowerQuery;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Engine;
using Xlide.Vbe.Shim.Interop;
using Xlide.Vbe.Shim.PowerQuery;

namespace Xlide.Vbe.Shim.AddIn;

/*
 * POWER QUERY (Excel): workbook queries, connections, load targets, DataMashup groups, and
 * live data previews (see AddInSession.PowerQuery.Preview.cs).
 *
 * ONE BRAIN, TWO DOORS. Both the UI bridge (`powerQuery` messages) and the HTTP api (`powerquery`
 * route) execute through HandlePowerQueryOnHost. All COM objects (Workbook, Queries, WorkbookQuery,
 * Connections, OLEDBConnection, Model, CustomXMLParts) are owned and deterministically disposed on
 * the host STA thread via `using var`. Never writes to DataMashup CustomXMLParts directly; all
 * live mutations go through Excel's Workbook.Queries and Workbook.Connections COM interfaces.
 *
 * Refresh, Load, and Live Preview operations can block Excel's STA thread or raise native Excel
 * dialogs (credentials, privacy levels, formula firewall). From the WebView2 UI, these actions are
 * ALWAYS deferred via RunOnHostThread so they never execute inside a WebMessageReceived callback.
 */
internal sealed partial class AddInSession
{
    private string HandlePowerQueryCatalogPool(Dictionary<string, string> args)
    {
        args.TryGetValue("name", out var name);
        args.TryGetValue("namespace", out var ns);
        args.TryGetValue("prefix", out var prefix);
        args.TryGetValue("search", out var search);
        args.TryGetValue("kind", out var kind);
        var limit = args.TryGetValue("limit", out var limRaw)
            && int.TryParse(limRaw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed)
            ? parsed
            : 80;

        var script =
            $"window.xlidePowerQuery ? window.xlidePowerQuery.catalog({{ name: {JsonString(name?.Trim() ?? string.Empty)}, namespace: {JsonString(ns?.Trim() ?? string.Empty)}, prefix: {JsonString(prefix?.Trim() ?? string.Empty)}, search: {JsonString(search?.Trim() ?? string.Empty)}, kind: {JsonString(kind?.Trim() ?? string.Empty)}, limit: {limit} }}) : {{ ok: false, refusal: \"Power Query catalog is not loaded on the editor page.\" }}";
        return RunPqPageJson("catalog", script);
    }

    private string HandlePowerQueryEngineAnalyzePool(
        Dictionary<string, string> args,
        string body,
        string actionName = "engineAnalyze"
    )
    {
        if (_analysis?.Engine is not { } pqEngine)
        {
            return SerializeMutation(
                false,
                actionName,
                null,
                null,
                null,
                0,
                null,
                "The analysis engine is not running.",
                null
            );
        }

        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();
        string? formula = null;
        string? rawObjectBody = null;
        var hasBody = !string.IsNullOrWhiteSpace(body);

        PowerQueryFormulaInput[]? workbookQueries = null;

        if (hasBody)
        {
            var trimmedBody = body.Trim();

            if (trimmedBody.StartsWith('{'))
            {
                try
                {
                    using var doc = JsonDocument.Parse(trimmedBody);

                    if (
                        doc.RootElement.ValueKind == JsonValueKind.Object
                        && (doc.RootElement.TryGetProperty("queries", out _)
                            || doc.RootElement.TryGetProperty("graph", out _))
                    )
                    {
                        rawObjectBody = trimmedBody;
                    }
                }

                catch
                {
                    // Fall through to strict parser below for a clear syntax refusal.
                }
            }
        }

        if (rawObjectBody is null)
        {
            var (payload, payloadErr) = ParseWritePayloadStrict(args, body);

            if (payloadErr is not null)
            {
                return SerializeMutation(false, actionName, projectArg, trimmedName, null, 0, null, payloadErr, null);
            }

            trimmedName = payload.Name?.Trim();
            formula = payload.Formula;
        }

        if (rawObjectBody is null && formula is null && !string.IsNullOrWhiteSpace(trimmedName))
        {
            if (!string.Equals(HostApp.Name, "excel", StringComparison.OrdinalIgnoreCase))
            {
                return SerializeMutation(
                    false,
                    actionName,
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    "Workbook Power Query lookup requires Excel.",
                    null
                );
            }

            var fetched = FetchLightweightFormulasOnPool(projectArg, trimmedName);
            workbookQueries = fetched.Value?.Queries;
            var found = workbookQueries?.FirstOrDefault(
                q => string.Equals(q.Name, trimmedName, StringComparison.OrdinalIgnoreCase)
            );

            if (found is null)
            {
                return SerializeMutation(
                    false,
                    actionName,
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    fetched.Refusal ?? fetched.Value?.Refusal ?? $"Query '{trimmedName}' was not found.",
                    null
                );
            }

            formula = found.Formula;
            trimmedName = found.Name;
        }

        if (rawObjectBody is null && string.IsNullOrWhiteSpace(formula))
        {
            return SerializeMutation(
                false,
                actionName,
                projectArg,
                trimmedName,
                null,
                0,
                null,
                "Pass name=<query> or POST an M formula body to analyze.",
                null
            );
        }

        try
        {
            using var deadline = new CancellationTokenSource(TimeSpan.FromSeconds(8));
            var result = rawObjectBody is not null
                ? pqEngine
                    .PowerQueryAnalyzeRawJsonAsync(rawObjectBody, deadline.Token)
                    .GetAwaiter()
                    .GetResult()
                : pqEngine
                    .PowerQueryAnalyzeAsync(formula!, deadline.Token)
                    .GetAwaiter()
                    .GetResult();

            if (result is not { } json)
            {
                return SerializeMutation(
                    false,
                    actionName,
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    "The engine did not answer the Power Query analysis request.",
                    null
                );
            }

            if (
                rawObjectBody is null
                    && !string.IsNullOrWhiteSpace(trimmedName)
                    && workbookQueries is { Length: > 0 } wbQueries
                    && (wbQueries.Length > 1 || formula!.Contains(trimmedName, StringComparison.OrdinalIgnoreCase))
                    && json.ValueKind == JsonValueKind.Object
            )
            {
                var mergedWithCycles = TryMergeWorkbookCyclesIntoAnalysis(json, formula!, trimmedName, wbQueries);

                if (mergedWithCycles is not null)
                {
                    return mergedWithCycles;
                }
            }

            var raw = json.GetRawText();
            // Preserve the standard HTTP API contract (`ok: true`) on success payloads.
            return raw.StartsWith('{') ? "{\"ok\":true," + raw[1..] : raw;
        }

        catch (Exception ex)
        {
            Log.Error($"powerquery {actionName} failed: {ex.Message}");
            return SerializeMutation(false, actionName, projectArg, trimmedName, null, 0, null, ex.Message, null);
        }
    }

    private static string BuildSingleQueryAnalyzePayload(string formula)
    {
        var buffer = new System.Buffers.ArrayBufferWriter<byte>(formula.Length + 32);

        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            writer.WriteString("formula", formula);
            writer.WriteEndObject();
        }

        return System.Text.Encoding.UTF8.GetString(buffer.WrittenSpan);
    }

    private string? TryMergeWorkbookCyclesIntoAnalysis(
        JsonElement upstreamJson,
        string formula,
        string queryName,
        PowerQueryFormulaInput[] wbQueries
    )
    {
        if (
            upstreamJson.TryGetProperty("cycles", out var existingCycles)
            && existingCycles.ValueKind == JsonValueKind.Array
            && existingCycles.GetArrayLength() > 0
        )
        {
            return null;
        }

        var upstreamDiagnosticsRaw = upstreamJson.TryGetProperty("diagnostics", out var diagProp)
            && diagProp.ValueKind == JsonValueKind.Array
            ? diagProp.GetRawText()
            : "[]";

        var inputsJson = JsonSerializer.Serialize(wbQueries, PowerQueryJsonContext.Default.PowerQueryFormulaInputArray);
        var script = "window.xlidePowerQuery ? (function() { "
            + $"var lin = window.xlidePowerQuery.lineage({inputsJson}, {JsonString(queryName)}); "
            + "var cyc = lin && Array.isArray(lin.cycles) ? lin.cycles : []; "
            + "if (cyc.length === 0) return null; "
            + $"var merged = window.xlidePowerQuery.analyzeFromUpstream({JsonString(formula)}, {upstreamDiagnosticsRaw}, cyc, {JsonString(queryName)}); "
            + "return { cycles: cyc, merged: merged }; "
            + "})() : null";

        var (answered, _, pageJson, err) = RunPageScript(script, null, 8000);

        if (!answered || err is not null || string.IsNullOrWhiteSpace(pageJson) || pageJson == "null")
        {
            return null;
        }

        try
        {
            using var doc = JsonDocument.Parse(pageJson);
            var root = doc.RootElement;

            if (
                root.ValueKind != JsonValueKind.Object
                || !root.TryGetProperty("cycles", out var cycEl)
                || cycEl.ValueKind != JsonValueKind.Array
                || cycEl.GetArrayLength() == 0
            )
            {
                return null;
            }

            var hasMerged = root.TryGetProperty("merged", out var mergedEl)
                && mergedEl.ValueKind == JsonValueKind.Object;
            var buffer = new System.Buffers.ArrayBufferWriter<byte>(pageJson.Length + 256);

            using (var writer = new Utf8JsonWriter(buffer))
            {
                writer.WriteStartObject();
                writer.WriteBoolean("ok", true);

                var wroteCycles = false;
                var wroteDiagnostics = false;
                var wroteErrors = false;
                var wroteWarnings = false;
                var wroteInfos = false;

                foreach (var prop in upstreamJson.EnumerateObject())
                {
                    if (string.Equals(prop.Name, "ok", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    if (string.Equals(prop.Name, "cycles", StringComparison.Ordinal))
                    {
                        writer.WritePropertyName("cycles");
                        cycEl.WriteTo(writer);
                        wroteCycles = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "diagnostics", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("diagnostics", out var mergedDiags)
                    )
                    {
                        writer.WritePropertyName("diagnostics");
                        mergedDiags.WriteTo(writer);
                        wroteDiagnostics = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "errorCount", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("errorCount", out var mergedErrs)
                    )
                    {
                        writer.WritePropertyName("errorCount");
                        mergedErrs.WriteTo(writer);
                        wroteErrors = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "warningCount", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("warningCount", out var mergedWarns)
                    )
                    {
                        writer.WritePropertyName("warningCount");
                        mergedWarns.WriteTo(writer);
                        wroteWarnings = true;
                        continue;
                    }

                    if (
                        hasMerged
                        && string.Equals(prop.Name, "infoCount", StringComparison.Ordinal)
                        && mergedEl.TryGetProperty("infoCount", out var mergedInfos)
                    )
                    {
                        writer.WritePropertyName("infoCount");
                        mergedInfos.WriteTo(writer);
                        wroteInfos = true;
                        continue;
                    }

                    prop.WriteTo(writer);
                }

                if (!wroteCycles)
                {
                    writer.WritePropertyName("cycles");
                    cycEl.WriteTo(writer);
                }

                if (hasMerged && !wroteDiagnostics && mergedEl.TryGetProperty("diagnostics", out var extraDiags))
                {
                    writer.WritePropertyName("diagnostics");
                    extraDiags.WriteTo(writer);
                }

                if (hasMerged && !wroteErrors && mergedEl.TryGetProperty("errorCount", out var extraErrs))
                {
                    writer.WritePropertyName("errorCount");
                    extraErrs.WriteTo(writer);
                }

                if (hasMerged && !wroteWarnings && mergedEl.TryGetProperty("warningCount", out var extraWarns))
                {
                    writer.WritePropertyName("warningCount");
                    extraWarns.WriteTo(writer);
                }

                if (hasMerged && !wroteInfos && mergedEl.TryGetProperty("infoCount", out var extraInfos))
                {
                    writer.WritePropertyName("infoCount");
                    extraInfos.WriteTo(writer);
                }

                writer.WriteEndObject();
            }

            return System.Text.Encoding.UTF8.GetString(buffer.WrittenSpan);
        }

        catch
        {
            return null;
        }
    }

    private string HandlePowerQueryAnalyzePool(Dictionary<string, string> args, string body) =>
        HandlePowerQueryEngineAnalyzePool(args, body, "analyze");

    private string HandlePowerQueryOutlinePool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();

        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "outline", projectArg, trimmedName, null, 0, null, parseError, null);
        }

        var resolvedName = payload.Name?.Trim();
        var formula = payload.Formula;

        if (formula is null)
        {
            var fetched = FetchLightweightFormulasOnPool(projectArg, resolvedName);
            var wb = fetched.Value;
            var found = wb?.Queries.FirstOrDefault(
                q => !string.IsNullOrWhiteSpace(resolvedName)
                    && string.Equals(q.Name, resolvedName, StringComparison.OrdinalIgnoreCase)
            );

            if (found is null)
            {
                return SerializeMutation(
                    false,
                    "outline",
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    fetched.Refusal ?? wb?.Refusal
                        ?? (string.IsNullOrWhiteSpace(trimmedName)
                            ? "Pass name=<query> or POST an M formula body to outline."
                            : $"Query '{trimmedName}' was not found."),
                    null
                );
            }

            formula = found.Formula;
        }

        var script =
            $"window.xlidePowerQuery ? window.xlidePowerQuery.outline({JsonString(formula)}) : {{ ok: false, refusal: \"Power Query parser is not loaded on the editor page.\" }}";
        return RunPqPageJson("outline", script);
    }

    private string HandlePowerQueryLineagePool(Dictionary<string, string> args)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();

        var fetched = FetchLightweightFormulasOnPool(projectArg, trimmedName);
        var wb = fetched.Value;

        if (!fetched.Ok || wb is null || wb.Refusal is not null)
        {
            return SerializeMutation(
                false,
                "lineage",
                projectArg,
                trimmedName,
                null,
                0,
                null,
                fetched.Refusal ?? wb?.Refusal ?? "Workbook project was not found.",
                null
            );
        }

        var inputsJson = JsonSerializer.Serialize(
            wb.Queries,
            PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
        );
        var focusExpr = string.IsNullOrWhiteSpace(trimmedName) ? "null" : JsonString(trimmedName);
        var script =
            $"window.xlidePowerQuery ? Object.assign({{ project: {JsonString(wb.Display)} }}, window.xlidePowerQuery.lineage({inputsJson}, {focusExpr})) : {{ ok: false, refusal: \"Power Query lineage engine is not loaded on the editor page.\" }}";
        return RunPqPageJson("lineage", script);
    }

    private string HandlePowerQueryReferencesPool(Dictionary<string, string> args)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();

        if (string.IsNullOrWhiteSpace(trimmedName))
        {
            return SerializeMutation(
                false,
                "references",
                projectArg,
                null,
                null,
                0,
                null,
                "Query name is required (pass name=<query>).",
                null
            );
        }

        var fetched = FetchLightweightFormulasOnPool(projectArg, trimmedName);
        var wb = fetched.Value;

        if (!fetched.Ok || wb is null || wb.Refusal is not null)
        {
            return SerializeMutation(
                false,
                "references",
                projectArg,
                trimmedName,
                null,
                0,
                null,
                fetched.Refusal ?? wb?.Refusal ?? "Workbook project was not found.",
                null
            );
        }

        var inputsJson = JsonSerializer.Serialize(
            wb.Queries,
            PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
        );
        var script =
            $"window.xlidePowerQuery ? Object.assign({{ project: {JsonString(wb.Display)} }}, window.xlidePowerQuery.references({inputsJson}, {JsonString(trimmedName)})) : {{ ok: false, refusal: \"Power Query reference engine is not loaded on the editor page.\" }}";
        return RunPqPageJson("references", script);
    }

    private string HandlePowerQueryFormatPool(Dictionary<string, string> args, string body)
    {
        args.TryGetValue("project", out var projectArg);
        args.TryGetValue("name", out var nameArg);
        var trimmedName = nameArg?.Trim();
        var apply = ParseOptionalBool(args, "apply") == true;

        var resolvedProject = projectArg?.Trim();
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            return SerializeMutation(false, "format", projectArg, trimmedName, null, 0, null, parseError, null);
        }

        var resolvedName = payload.Name?.Trim();
        var formula = payload.Formula;

        if (formula is null)
        {
            var fetched = FetchLightweightFormulasOnPool(projectArg, resolvedName);
            var wb = fetched.Value;
            var found = wb?.Queries.FirstOrDefault(
                q => !string.IsNullOrWhiteSpace(resolvedName)
                    && string.Equals(q.Name, resolvedName, StringComparison.OrdinalIgnoreCase)
            );

            if (wb is null || wb.Refusal is not null || found is null)
            {
                return SerializeMutation(
                    false,
                    "format",
                    projectArg,
                    trimmedName,
                    null,
                    0,
                    null,
                    fetched.Refusal ?? wb?.Refusal
                        ?? (string.IsNullOrWhiteSpace(trimmedName)
                            ? "Pass name=<query> or POST an M formula body to format."
                            : $"Query '{trimmedName}' was not found."),
                    null
                );
            }

            formula = found.Formula;
            resolvedProject = wb.ProjectId;
            resolvedName = found.Name;
        }

        var script =
            $"window.xlidePowerQuery ? window.xlidePowerQuery.format({JsonString(formula)}) : {{ ok: false, refusal: \"Power Query formatter is not loaded on the editor page.\" }}";
        var formatJson = RunPqPageJson("format", script);

        if (!apply)
        {
            return formatJson;
        }

        if (string.IsNullOrWhiteSpace(resolvedName))
        {
            return SerializeMutation(
                false,
                "format",
                resolvedProject,
                null,
                null,
                0,
                null,
                "apply=1 requires name=<query>.",
                null
            );
        }

        string? formatted = null;
        var changed = true;

        try
        {
            using var doc = JsonDocument.Parse(formatJson);

            if (doc.RootElement.TryGetProperty("formatted", out var f))
            {
                formatted = f.GetString();
            }

            if (
                doc.RootElement.TryGetProperty("changed", out var c)
                && c.ValueKind is JsonValueKind.True or JsonValueKind.False
            )
            {
                changed = c.GetBoolean();
            }
        }

        catch
        {
            // Fall through to refusal.
        }

        if (formatted is null)
        {
            return formatJson;
        }

        if (!changed)
        {
            return SerializeMutation(
                true,
                "format",
                DisplayFromProjectId(resolvedProject) ?? resolvedProject,
                resolvedName,
                null,
                0,
                $"'{resolvedName}' is already formatted (no workbook change).",
                null,
                null
            );
        }

        var updateArgs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["action"] = "update",
            ["name"] = resolvedName
        };

        if (!string.IsNullOrWhiteSpace(resolvedProject))
        {
            updateArgs["project"] = resolvedProject;
        }

        var writeBody = JsonSerializer.Serialize(
            new PowerQueryWriteBody(resolvedName, null, formatted, null, null, null, null),
            PowerQueryJsonContext.Default.PowerQueryWriteBody
        );
        return CrossToHostJson(
            "powerquery",
            ResolveBudget(args, 5),
            () => HandlePowerQueryOnHost(updateArgs, writeBody)
        );
    }

    private string HandlePowerQueryUpdatePool(Dictionary<string, string> args, string body, bool onHostThread)
    {
        var (payload, parseError) = ParseWritePayloadStrict(args, body);

        if (parseError is not null)
        {
            args.TryGetValue("project", out var projectArg);
            args.TryGetValue("name", out var nameArg);
            return SerializeMutation(false, "update", projectArg, nameArg, null, 0, null, parseError, null);
        }

        var rewriteRefs = payload.RewriteReferences ?? false;
        var hasManualRelated = payload.RelatedUpdates is { Length: > 0 };

        if (rewriteRefs && !hasManualRelated && !string.IsNullOrWhiteSpace(payload.NewName))
        {
            if (onHostThread)
            {
                return InsideDoorHttpOnlyRefusal("update (rewriteReferences=1)");
            }

            args.TryGetValue("project", out var projectArg);
            var queryName = payload.Name?.Trim() ?? string.Empty;
            var newName = payload.NewName.Trim();

            if (!string.IsNullOrWhiteSpace(queryName) && !string.Equals(queryName, newName, StringComparison.Ordinal))
            {
                var fetched = FetchLightweightFormulasOnPool(projectArg, queryName);
                var wb = fetched.Value;

                if (!fetched.Ok || wb is null || wb.Refusal is not null)
                {
                    return SerializeMutation(
                        false,
                        "update",
                        projectArg,
                        queryName,
                        newName,
                        0,
                        null,
                        fetched.Refusal ?? wb?.Refusal ?? "Workbook project was not found.",
                        null
                    );
                }

                var queriesForRewrite = payload.Formula is not null
                    ?
                    [
                        .. wb.Queries.Select(
                            q => string.Equals(q.Name, queryName, StringComparison.OrdinalIgnoreCase)
                                ? q with { Formula = payload.Formula }
                                : q
                        )
                    ]
                    : wb.Queries;
                var inputsJson = JsonSerializer.Serialize(
                    queriesForRewrite,
                    PowerQueryJsonContext.Default.PowerQueryFormulaInputArray
                );
                var script =
                    $"window.xlidePowerQuery ? window.xlidePowerQuery.rewriteReferences({inputsJson}, {JsonString(queryName)}, {JsonString(newName)}) : null";
                var (answered, _, rewriteJson, err) = RunPageScript(script, null, 8000);

                if (!answered || err is not null || string.IsNullOrWhiteSpace(rewriteJson) || rewriteJson == "null")
                {
                    // Never silently rename without rewriting references when rewriteReferences=1 was requested.
                    return SerializeMutation(
                        false,
                        "update",
                        wb.Display,
                        queryName,
                        newName,
                        0,
                        null,
                        err
                            ?? "Could not compute dependent reference rewrites on the editor page; rename cancelled to keep references intact.",
                        null
                    );
                }

                PowerQueryRelatedUpdate[]? computed;

                try
                {
                    using var doc = JsonDocument.Parse(rewriteJson);
                    computed = doc.RootElement.TryGetProperty("relatedUpdates", out var relEl)
                        ? JsonSerializer.Deserialize(
                            relEl.GetRawText(),
                            PowerQueryJsonContext.Default.PowerQueryRelatedUpdateArray
                        )
                        : [];
                }

                catch (Exception ex)
                {
                    return SerializeMutation(
                        false,
                        "update",
                        wb.Display,
                        queryName,
                        newName,
                        0,
                        null,
                        $"Could not parse dependent reference rewrites: {ex.Message}",
                        null
                    );
                }

                // Pin the exact resolved workbook so host write cannot target a different workbook.
                var pinnedArgs = new Dictionary<string, string>(args, StringComparer.OrdinalIgnoreCase)
                {
                    ["project"] = wb.ProjectId
                };
                var enriched = payload with { RelatedUpdates = computed ?? [] };
                var enrichedJson = JsonSerializer.Serialize(
                    enriched,
                    PowerQueryJsonContext.Default.PowerQueryWriteBody
                );
                return CrossToHostJson(
                    "powerquery",
                    ResolveBudget(args, 5),
                    () => HandlePowerQueryOnHost(pinnedArgs, enrichedJson)
                );
            }
        }

        return CrossToHostJson("powerquery", ResolveBudget(args, 5), () => HandlePowerQueryOnHost(args, body));
    }

    private string CrossToHostJson(string routeName, TimeSpan budget, Func<string> work)
    {
        var result = CrossToHostWithBudget(routeName, budget, work);

        if (result.Ok && result.Value is not null)
        {
            return result.Value;
        }

        return SerializeMutation(
            false,
            routeName,
            null,
            null,
            null,
            0,
            null,
            result.Refusal ?? $"Power Query '{routeName}' failed.",
            null
        );
    }

    private HostCrossingResult<T> CrossToHostWithBudget<T>(string routeName, TimeSpan budget, Func<T> work)
    {
        if (Environment.CurrentManagedThreadId == _hostThreadId)
        {
            try
            {
                return new HostCrossingResult<T>(true, work(), null);
            }

            catch (Exception ex)
            {
                return new HostCrossingResult<T>(false, default, ex.Message);
            }
        }

        var surface = _editorSurface;

        if (surface is null)
        {
            return new HostCrossingResult<T>(false, default, "Editor surface is not running.");
        }

        var began = Environment.TickCount64;
        var timedOut = 0;
        var done = new TaskCompletionSource<HostCrossingResult<T>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var queued = surface.RunOnHostThread(() =>
        {
            if (Volatile.Read(ref timedOut) != 0)
            {
                return;
            }

            _laneHolder = routeName;
            Interlocked.Exchange(ref _laneHeldSince, Environment.TickCount64);

            try
            {
                PerfCounters.Marshal(Environment.TickCount64 - began);
                done.TrySetResult(new HostCrossingResult<T>(true, work(), null));
            }

            catch (Exception ex)
            {
                done.TrySetResult(new HostCrossingResult<T>(false, default, ex.Message));
            }

            finally
            {
                _laneHolder = null;
            }
        });

        if (!queued)
        {
            return new HostCrossingResult<T>(false, default, "Editor host thread is no longer accepting work.");
        }

        if (!done.Task.Wait(budget))
        {
            Interlocked.Exchange(ref timedOut, 1);
            return new HostCrossingResult<T>(
                false,
                default,
                $"Power Query '{routeName}' did not finish within {(int)budget.TotalSeconds}s (Excel may be waiting on a dialog or slow data source)."
            );
        }

        return done.Task.Result;
    }
}
