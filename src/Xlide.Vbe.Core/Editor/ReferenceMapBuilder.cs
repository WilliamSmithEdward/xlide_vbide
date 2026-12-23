using System.Text;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Editor;

/// <summary>Input module snapshot for <see cref="ReferenceMapBuilder"/>.</summary>
public sealed record ReferenceMapSourceModule(string Name, int Kind, string Source);

/// <summary>Module entry in a computed project reference map (#494).</summary>
public sealed record ReferenceMapModule(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind
);

/// <summary>Procedure entry in a computed project reference map (#494).</summary>
public sealed record ReferenceMapProcedure(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("visibility")] string Visibility,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("isEventHandler")] bool IsEventHandler
);

/// <summary>Directed call/reference edge from one procedure to another (#494).</summary>
public sealed record ReferenceMapEdge(
    [property: JsonPropertyName("fromModule")] string FromModule,
    [property: JsonPropertyName("fromProcedure")] string FromProcedure,
    [property: JsonPropertyName("toModule")] string ToModule,
    [property: JsonPropertyName("toProcedure")] string ToProcedure,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("crossModule")] bool CrossModule
);

/// <summary>Complete project reference map returned to the UI or exported as text (#494).</summary>
public sealed record ReferenceMapResult(
    [property: JsonPropertyName("project")] string Project,
    [property: JsonPropertyName("modules")] ReferenceMapModule[] Modules,
    [property: JsonPropertyName("procedures")] ReferenceMapProcedure[] Procedures,
    [property: JsonPropertyName("edges")] ReferenceMapEdge[] Edges
);

/// <summary>
/// Builds a deterministic cross-procedure and cross-module call/reference map for a VBA project (#494).
/// </summary>
public static partial class ReferenceMapBuilder
{
    private const int KindStandard = 1;
    private const int KindClass = 2;
    private const int KindForm = 3;

    [GeneratedRegex(
        @"^\s*(?:(?<vis>Public|Private|Friend)\s+)?(?:Static\s+)?(?<kind>Sub|Function|Property\s+(?:Get|Let|Set))\s+(?<name>[A-Za-z_][A-Za-z0-9_]*)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex ProcedureHeaderRegex();

    [GeneratedRegex(@"^\s*End\s+(?:Sub|Function|Property)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex ProcedureEndRegex();

    [GeneratedRegex(@":\s*End\s+(?:Sub|Function|Property)\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex SingleLineProcedureEndRegex();

    [GeneratedRegex(
        @"\b(?:Dim|Private|Public|Static|ByVal|ByRef|Optional)\s+(?<var>[A-Za-z_][A-Za-z0-9_]*)\s+As\s+(?:New\s+)?(?<type>[A-Za-z_][A-Za-z0-9_]*)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex TypedDeclarationRegex();

    [GeneratedRegex(
        @"(?:(?<recv>[A-Za-z_][A-Za-z0-9_]*)\s*\.\s*)?(?<ident>[A-Za-z_][A-Za-z0-9_]*)",
        RegexOptions.CultureInvariant
    )]
    private static partial Regex IdentifierOrMemberRegex();

    private static readonly HashSet<string> VbaKeywords =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "And",
        "As",
        "ByRef",
        "ByVal",
        "Call",
        "Case",
        "Const",
        "Declare",
        "Dim",
        "Do",
        "Each",
        "Else",
        "ElseIf",
        "End",
        "Enum",
        "Eqv",
        "Error",
        "Exit",
        "False",
        "For",
        "Friend",
        "Function",
        "Get",
        "GoSub",
        "GoTo",
        "If",
        "Imp",
        "In",
        "Is",
        "Let",
        "Lib",
        "Like",
        "Loop",
        "Me",
        "Mod",
        "New",
        "Next",
        "Not",
        "Nothing",
        "Null",
        "On",
        "Option",
        "Optional",
        "Or",
        "ParamArray",
        "Preserve",
        "Private",
        "Property",
        "Public",
        "RaiseEvent",
        "ReDim",
        "Rem",
        "Resume",
        "Select",
        "Set",
        "Static",
        "Step",
        "Stop",
        "Sub",
        "Then",
        "To",
        "True",
        "Type",
        "Until",
        "Wend",
        "While",
        "With",
        "WithEvents",
        "Xor"
    ];

    private static string KindLabel(int kind) => kind switch
    {
        KindStandard => "Standard",
        KindClass => "Class",
        KindForm => "UserForm",
        _ => "Document"
    };

    private static bool IsLikelyEventHandler(string procName, int moduleKind)
    {
        if (
            procName.Equals("Class_Initialize", StringComparison.OrdinalIgnoreCase)
            || procName.Equals("Class_Terminate", StringComparison.OrdinalIgnoreCase)
            || procName.Equals("UserForm_Initialize", StringComparison.OrdinalIgnoreCase)
            || procName.Equals("UserForm_Terminate", StringComparison.OrdinalIgnoreCase)
            || procName.Equals("UserForm_Activate", StringComparison.OrdinalIgnoreCase)
            || procName.Equals("UserForm_QueryClose", StringComparison.OrdinalIgnoreCase)
        )
        {
            return true;
        }

        if (moduleKind != KindStandard && procName.Contains('_', StringComparison.Ordinal))
        {
            return true;
        }

        return false;
    }

    public static ReferenceMapResult Build(string projectName, IReadOnlyList<ReferenceMapSourceModule> sources)
    {
        var orderedSources = sources
            .OrderBy(s => s.Name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var modules = new List<ReferenceMapModule>(orderedSources.Count);
        var procedures = new List<ReferenceMapProcedure>();
        var parsedModules = new List<ParsedModule>(orderedSources.Count);

        // Lookup tables:
        // 1. Exact (module -> (procName -> proc))
        var byModuleAndName = new Dictionary<string, Dictionary<string, ReferenceMapProcedure>>(
            StringComparer.OrdinalIgnoreCase
        );
        // 2. Public/Friend procedures in standard modules (procName -> list of procs)
        var globalStandardProcs = new Dictionary<string, List<ReferenceMapProcedure>>(StringComparer.OrdinalIgnoreCase);

        foreach (var src in orderedSources)
        {
            modules.Add(new ReferenceMapModule(src.Name, KindLabel(src.Kind)));
            var procMap = new Dictionary<string, ReferenceMapProcedure>(StringComparer.OrdinalIgnoreCase);
            byModuleAndName[src.Name] = procMap;

            var lines = SplitLines(src.Source);
            var moduleTypedVars = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var parsedProcs = new List<ParsedProcedure>();

            ParsedProcedure? current = null;

            for (var i = 0; i < lines.Length; i++)
            {
                var stripped = StripCommentsAndStrings(lines[i]);

                if (current is null)
                {
                    CollectTypedDeclarations(stripped, moduleTypedVars);

                    var header = ProcedureHeaderRegex().Match(stripped);

                    if (header.Success)
                    {
                        var vis = header.Groups["vis"].Success
                            ? NormalizeVisibility(header.Groups["vis"].Value)
                            : "Public";
                        var procKind = Regex.Replace(header.Groups["kind"].Value.Trim(), @"\s+", " ");
                        var procName = header.Groups["name"].Value;
                        var proc = new ReferenceMapProcedure(
                            src.Name,
                            procName,
                            procKind,
                            vis,
                            i + 1,
                            IsLikelyEventHandler(procName, src.Kind)
                        );

                        procedures.Add(proc);
                        procMap.TryAdd(procName, proc);

                        if (
                            src.Kind == KindStandard
                            && !string.Equals(vis, "Private", StringComparison.OrdinalIgnoreCase)
                        )
                        {
                            if (!globalStandardProcs.TryGetValue(procName, out var list))
                            {
                                list = [];
                                globalStandardProcs[procName] = list;
                            }

                            list.Add(proc);
                        }

                        var localTypedVars = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                        CollectTypedDeclarations(stripped, localTypedVars);
                        current = new ParsedProcedure(proc, i + 1, localTypedVars);
                        parsedProcs.Add(current);

                        // Handle single-line procedures such as `Sub Foo(): End Sub`.
                        if (SingleLineProcedureEndRegex().IsMatch(stripped))
                        {
                            current.EndLineIndex = i;
                            current = null;
                        }
                    }
                }

                else
                {
                    if (ProcedureEndRegex().IsMatch(stripped))
                    {
                        current.EndLineIndex = i;
                        current = null;
                    }

                    else
                    {
                        CollectTypedDeclarations(stripped, current.LocalTypedVars);
                    }
                }
            }

            if (current is not null)
            {
                current.EndLineIndex = lines.Length - 1;
            }

            parsedModules.Add(new ParsedModule(src, lines, moduleTypedVars, parsedProcs));
        }

        var edges = new List<ReferenceMapEdge>();
        var seenEdges = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var mod in parsedModules)
        {
            var ownProcs = byModuleAndName[mod.Source.Name];

            foreach (var proc in mod.Procedures)
            {
                for (
                    var lineIdx = proc.BodyStartIndex;
                    lineIdx <= proc.EndLineIndex && lineIdx < mod.Lines.Length;
                    lineIdx++
                )
                {
                    var stripped = StripCommentsAndStrings(mod.Lines[lineIdx]);

                    if (string.IsNullOrWhiteSpace(stripped))
                    {
                        continue;
                    }

                    // Skip declaration-only lines (`Dim x As Foo`) so type/variable names aren't treated as calls.
                    if (IsPureDeclarationLine(stripped))
                    {
                        continue;
                    }

                    foreach (Match match in IdentifierOrMemberRegex().Matches(stripped))
                    {
                        var ident = match.Groups["ident"].Value;

                        if (VbaKeywords.Contains(ident))
                        {
                            continue;
                        }

                        var recv = match.Groups["recv"].Success ? match.Groups["recv"].Value : null;
                        ReferenceMapProcedure? target = null;

                        if (recv is not null)
                        {
                            if (recv.Equals("Me", StringComparison.OrdinalIgnoreCase))
                            {
                                ownProcs.TryGetValue(ident, out target);
                            }

                            else if (byModuleAndName.TryGetValue(recv, out var recvModProcs))
                            {
                                // Qualified ModuleName.ProcName
                                recvModProcs.TryGetValue(ident, out target);
                            }

                            else if (
                                (proc.LocalTypedVars.TryGetValue(recv, out var typeName)
                                    || mod.ModuleTypedVars.TryGetValue(recv, out typeName))
                                && byModuleAndName.TryGetValue(typeName, out var typeModProcs)
                            )
                            {
                                // Typed instance call: obj.ProcName where Dim obj As ClassName
                                typeModProcs.TryGetValue(ident, out target);
                            }
                        }

                        else
                        {
                            // Skip LHS return-value assignment inside a Function/Property Get (e.g., `MyFunc = 42`)
                            if (
                                ident.Equals(proc.Procedure.Name, StringComparison.OrdinalIgnoreCase)
                                && IsAssignmentTarget(stripped, match.Index + match.Length)
                            )
                            {
                                continue;
                            }

                            if (ownProcs.TryGetValue(ident, out var localTarget))
                            {
                                target = localTarget;
                            }

                            else if (
                                globalStandardProcs.TryGetValue(ident, out var candidates) && candidates.Count == 1
                            )
                            {
                                target = candidates[0];
                            }
                        }

                        if (target is null)
                        {
                            continue;
                        }

                        // Ignore direct self-name match on the header line or trivial self-reference if same proc &
                        // line.
                        if (
                            target.Module.Equals(proc.Procedure.Module, StringComparison.OrdinalIgnoreCase)
                            && target.Name.Equals(proc.Procedure.Name, StringComparison.OrdinalIgnoreCase)
                            && lineIdx + 1 == proc.Procedure.Line
                        )
                        {
                            continue;
                        }

                        var cross = !target.Module.Equals(proc.Procedure.Module, StringComparison.OrdinalIgnoreCase);
                        var edgeKey =
                            $"{proc.Procedure.Module}|{proc.Procedure.Name}|{target.Module}|{target.Name}|{lineIdx + 1}";

                        if (seenEdges.Add(edgeKey))
                        {
                            edges.Add(
                                new ReferenceMapEdge(
                                    proc.Procedure.Module,
                                    proc.Procedure.Name,
                                    target.Module,
                                    target.Name,
                                    lineIdx + 1,
                                    cross
                                )
                            );
                        }
                    }
                }
            }
        }

        return new ReferenceMapResult(projectName, [.. modules], [.. procedures], [.. edges]);
    }

    /// <summary>
    /// Formats a <see cref="ReferenceMapResult"/> as clean Markdown (used for external drag-export
    /// `.txt` files and server-side exports).
    /// </summary>
    public static string FormatMarkdown(
        ReferenceMapResult map,
        bool crossModuleOnly = true,
        bool includeUnreferenced = true
    )
    {
        var sb = new StringBuilder();
        var filteredEdges = crossModuleOnly ? [.. map.Edges.Where(e => e.CrossModule)] : map.Edges;

        sb.AppendLine($"# Reference Map: {map.Project}");
        sb.AppendLine();
        sb.AppendLine($"- Modules: {map.Modules.Length}");
        sb.AppendLine($"- Procedures: {map.Procedures.Length}");
        sb.AppendLine($"- {(crossModuleOnly ? "Cross-module calls" : "Calls")}: {filteredEdges.Length}");
        sb.AppendLine();

        sb.AppendLine("## Calls by Module");
        sb.AppendLine();

        if (filteredEdges.Length == 0)
        {
            sb.AppendLine("_No matching calls found._");
        }

        else
        {
            foreach (var group in filteredEdges
                .GroupBy(e => e.FromModule, StringComparer.OrdinalIgnoreCase)
                .OrderBy(g => g.Key, StringComparer.OrdinalIgnoreCase))
            {
                sb.AppendLine($"### {group.Key}");

                foreach (var edge in group
                    .OrderBy(e => e.Line)
                    .ThenBy(e => e.ToModule, StringComparer.OrdinalIgnoreCase))
                {
                    sb.AppendLine(
                        $"- `{edge.FromProcedure}` (line {edge.Line}) -> `{edge.ToModule}.{edge.ToProcedure}`"
                    );
                }

                sb.AppendLine();
            }
        }

        if (includeUnreferenced)
        {
            var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var edge in map.Edges)
            {
                referenced.Add($"{edge.ToModule}|{edge.ToProcedure}");
            }

            var unused = map.Procedures
                .Where(p => !p.IsEventHandler && !referenced.Contains($"{p.Module}|{p.Name}"))
                .OrderBy(p => p.Module, StringComparer.OrdinalIgnoreCase)
                .ThenBy(p => p.Line)
                .ToArray();

            sb.AppendLine("## Unreferenced Procedures");
            sb.AppendLine();

            if (unused.Length == 0)
            {
                sb.AppendLine("_None._");
            }

            else
            {
                foreach (var proc in unused)
                {
                    sb.AppendLine($"- `{proc.Module}.{proc.Name}` ({proc.Visibility} {proc.Kind}, line {proc.Line})");
                }
            }
        }

        return sb.ToString();
    }

    private static string NormalizeVisibility(string raw) =>
        raw.Equals("Private", StringComparison.OrdinalIgnoreCase)
            ? "Private"
            : raw.Equals("Friend", StringComparison.OrdinalIgnoreCase) ? "Friend" : "Public";

    private static void CollectTypedDeclarations(string stripped, Dictionary<string, string> target)
    {
        foreach (Match m in TypedDeclarationRegex().Matches(stripped))
        {
            target[m.Groups["var"].Value] = m.Groups["type"].Value;
        }
    }

    private static bool IsPureDeclarationLine(string stripped)
    {
        var trimmed = stripped.TrimStart();
        return trimmed.StartsWith("Dim ", StringComparison.OrdinalIgnoreCase)
            || trimmed.StartsWith("Const ", StringComparison.OrdinalIgnoreCase)
            || trimmed.StartsWith("Static ", StringComparison.OrdinalIgnoreCase)
            || trimmed.StartsWith("Option ", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsAssignmentTarget(string stripped, int afterIdentIndex)
    {
        var i = afterIdentIndex;

        while (i < stripped.Length && char.IsWhiteSpace(stripped[i]))
        {
            i++;
        }

        return i < stripped.Length && stripped[i] == '=';
    }

    private static string[] SplitLines(string source) =>
        string.IsNullOrEmpty(source)
            ? []
            : source
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Replace('\r', '\n')
                .Split('\n');

    private static string StripCommentsAndStrings(string line)
    {
        var sb = new StringBuilder(line.Length);
        var inString = false;

        for (var i = 0; i < line.Length; i++)
        {
            var ch = line[i];

            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        i++;
                    }

                    else
                    {
                        inString = false;
                    }
                }

                sb.Append(' ');
                continue;
            }

            if (ch == '"')
            {
                inString = true;
                sb.Append(' ');
                continue;
            }

            if (ch == '\'')
            {
                break;
            }

            sb.Append(ch);
        }

        return sb.ToString();
    }

    private sealed class ParsedProcedure(
        ReferenceMapProcedure procedure,
        int bodyStartIndex,
        Dictionary<string, string> localTypedVars
    )
    {
        public ReferenceMapProcedure Procedure { get; } = procedure;
        public int BodyStartIndex { get; } = bodyStartIndex;
        public int EndLineIndex { get; set; } = bodyStartIndex;
        public Dictionary<string, string> LocalTypedVars { get; } = localTypedVars;
    }

    private sealed class ParsedModule(
        ReferenceMapSourceModule source,
        string[] lines,
        Dictionary<string, string> moduleTypedVars,
        List<ParsedProcedure> procedures
    )
    {
        public ReferenceMapSourceModule Source { get; } = source;
        public string[] Lines { get; } = lines;
        public Dictionary<string, string> ModuleTypedVars { get; } = moduleTypedVars;
        public List<ParsedProcedure> Procedures { get; } = procedures;
    }
}
