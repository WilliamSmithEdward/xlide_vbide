using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Xlide.Vbe.Core.Editor;
using Xlide.Vbe.Shim.Com;
using Xlide.Vbe.Shim.Diagnostics;
using Xlide.Vbe.Shim.Interop;

namespace Xlide.Vbe.Shim.Editor;

/*
 * The VBA test runner, living where the tests live.
 *
 * The authoring surface is the one xlide_vscode ships - `' @xlide-test` directives over
 * zero-argument Subs in standard modules, the XlideAssert module's latched first-failure
 * protocol, a generated entry point returning one JSON object per test - so a project's
 * tests move between the two products without an edit. The EXECUTION is this product's own:
 * no staged copy, no owned hidden host, no PowerShell bridge. The tests run in the live
 * project through the same Application.Run road the Immediate window takes, one test per
 * call, and each result streams to the page as it lands.
 *
 * What the out-of-process runner had that this one deliberately does not: a watchdog that
 * can kill the host. In-process VBA cannot be preempted, so a test's `timeout=` metadata is
 * carried and shown but not enforced - the developer's Ctrl+Break remains the escape, the
 * same one the native F5 has.
 */
internal static partial class TestRunService
{
    internal const string AssertModuleName = "XlideAssert";
    internal const string DispatchModuleName = "XlideTestDispatch";
    internal const string RunnerModulePrefix = "XlideRun";

    /// <summary>
    /// The generated runner's entry point. IN THIS PRODUCT'S OWN NAME SPACE because Access's
    /// `Application.Run` takes a bare procedure name - it has no module to qualify it with - so
    /// a plainly named `RunTest` would be resolved against the developer's own procedures, and
    /// `RunTest` is a name a project full of tests could very well already have.
    /// </summary>
    internal const string RunnerProcedureName = "XlideRunTest";
    private const int StandardModule = 1;
    private const int DesignMode = 2;

    /// <summary>One discovered test: identity, place, and every directive fact about it.</summary>
    internal sealed record TestCase(
        string Module,
        string Procedure,
        string Id,
        int Line,
        string[] Tags,
        string? Owner,
        string? Requirement,
        int? TimeoutMs,
        string? ExpectedError,
        string? SkipReason,
        string? XfailReason
    );

    /// <summary>One test's outcome, in the vocabulary the results table speaks.</summary>
    internal sealed record TestResult(
        string Id,
        string Module,
        string Procedure,
        int Line,
        string Status,
        string? Message,
        double DurationMs,
        string[] Output,
        string[] Tags
    );

    /// <summary>What a run selection means: nothing set runs everything discovered.</summary>
    internal sealed record Selection(string? Module, string? Test, string[] Tags);

    // ---------------------------------------------------------------- discovery

    /// <summary>
    /// Every standard module's name and whole text, read once. The module read is the
    /// expensive COM call here, and both consumers - test discovery and the dispatcher's
    /// target scan - used to make it separately, which doubled every run's project walk.
    /// The runner's own generated modules are left out; XlideAssert rides along because the
    /// dispatcher offers its public zero-argument Subs as targets, the way the sibling does.
    /// </summary>
    internal static List<(string Name, string Source)> ReadStandardModules(DispatchObject project)
    {
        var reads = new List<(string, string)>();
        using var components = project.GetObject("VBComponents");

        if (components is null)
        {
            return reads;
        }

        var count = components.GetInt32("Count");

        for (var i = 1; i <= count; i++)
        {
            using var component = components.GetItem(i);

            if (component is null || component.GetInt32("Type") != StandardModule)
            {
                continue;
            }

            var name = component.GetString("Name") ?? string.Empty;

            if (IsGeneratedModule(name) && !string.Equals(name, AssertModuleName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            using var code = component.GetObject("CodeModule");
            var lineCount = code?.GetInt32("CountOfLines") ?? 0;

            if (code is null || lineCount == 0)
            {
                continue;
            }

            reads.Add((name, code.CallToString("Lines", 1, lineCount)));
        }

        return reads;
    }

    /// <summary>
    /// Every test the project declares, walked straight off the live modules: standard modules
    /// only, a contiguous comment block ending immediately above a zero-argument PUBLIC Sub,
    /// carrying at least one `@xlide-test` directive. Private Subs are excluded here on
    /// purpose - the generated runner calls `Module.Proc`, which cannot compile against a
    /// Private target. (xlide_vscode discovers them and then fails the whole generated module;
    /// filed there rather than copied here.)
    /// </summary>
    internal static List<TestCase> DiscoverFrom(IReadOnlyList<(string Name, string Source)> modules)
    {
        var tests = new List<TestCase>();

        foreach (var (name, source) in modules)
        {
            if (string.Equals(name, AssertModuleName, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            tests.AddRange(DiscoverInSource(name, source));
        }

        tests.Sort((left, right) =>
        {
            var byModule = string.Compare(left.Module, right.Module, StringComparison.OrdinalIgnoreCase);
            return byModule != 0 ? byModule : left.Line.CompareTo(right.Line);
        });
        return tests;
    }

    /// <summary>
    /// The modules a RUN generates and removes again - never XlideAssert, which is the
    /// developer's and stays in their project between runs.
    ///
    /// That boundary is the whole point: these exist only while a run is in flight and nobody
    /// can be looking at them, so a run may take them away without asking, while removing the
    /// developer's own module would be destroying their work. The teardown asks THIS rather
    /// than spelling the two names again, which is where the pair had drifted into a second
    /// copy of itself.
    /// </summary>
    internal static bool IsRunScaffolding(string? name) =>
        name is { Length: > 0 }
            && (string.Equals(name, DispatchModuleName, StringComparison.OrdinalIgnoreCase)
                || name.StartsWith(RunnerModulePrefix, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// Transient modules created by XLIDE at runtime (test-run scaffolding and the Immediate
    /// scratch module), never the developer's persistent XlideAssert module.
    /// </summary>
    internal static bool IsEphemeralGeneratedModule(string? name) =>
        IsRunScaffolding(name)
            || string.Equals(name, ImmediateEvaluator.ScratchModule, StringComparison.OrdinalIgnoreCase);

    internal static bool IsGeneratedModule(string name) =>
        string.Equals(name, AssertModuleName, StringComparison.OrdinalIgnoreCase) || IsEphemeralGeneratedModule(name);

    /// <summary>
    /// The directive grammar, ported line for line: `' @xlide-test`, `-skip`, `-xfail`, then
    /// key=value metadata with quoted or bare values, a bare `expected-error` meaning any, and
    /// a trailing ` -- comment` stripped before parsing.
    /// </summary>
    internal static List<TestCase> DiscoverInSource(string moduleName, string source)
    {
        var found = new List<TestCase>();
        var lines = source
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Split('\n');

        for (var index = 0; index < lines.Length; index++)
        {
            var declaration = ProcedureDeclaration().Match(lines[index]);

            if (
                !declaration.Success
                || declaration.Groups["access"].Value.Contains("Private", StringComparison.OrdinalIgnoreCase)
                || declaration.Groups["access"].Value.Contains("Friend", StringComparison.OrdinalIgnoreCase)
            )
            {
                continue;
            }

            var metadata = PrecedingDirectives(lines, index);

            if (metadata is null)
            {
                continue;
            }

            var procedure = declaration.Groups["name"].Value;
            found.Add(
                metadata with
                {
                    Module = moduleName,
                    Procedure = procedure,
                    Id = $"{moduleName}.{procedure}",
                    Line = index + 1
                }
            );
        }

        return found;
    }

    /// <summary>
    /// A zero-argument Sub's declaration line. The empty parentheses are required ON the
    /// declaration line - a parameter list continued with `_` is by definition not empty, and
    /// a test taking parameters is not runnable anyway.
    /// </summary>
    [GeneratedRegex(
        @"^\s*(?<access>(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?)Sub\s+(?<name>[^\W\d]\w*)\s*\(\s*\)",
        RegexOptions.IgnoreCase
    )]
    private static partial Regex ProcedureDeclaration();

    [GeneratedRegex(@"^\s*'\s*@(xlide-test(?:-(?<suffix>skip|xfail))?)\b(?<rest>.*)$", RegexOptions.IgnoreCase)]
    private static partial Regex DirectiveLine();

    [GeneratedRegex(@"^\s*'(?!'')[ \t]*@testmethod(?=$|\s|\()(?<rest>.*)$", RegexOptions.IgnoreCase)]
    private static partial Regex RubberduckTestMethodLine();

    [GeneratedRegex(@"^\s*'(?!'')[ \t]*@ignoretest(?=$|\s|\()(?<rest>.*)$", RegexOptions.IgnoreCase)]
    private static partial Regex RubberduckIgnoreTestLine();

    [GeneratedRegex(
        @"^(?:\(\s*(?:""(?<quoted>(?:[^""]|"""")*)""|(?<unquoted>[^)]*?))\s*\)|""(?<bare>(?:[^""]|"""")*)"")"
    )]
    private static partial Regex RubberduckOptionalArg();

    [GeneratedRegex("([A-Za-z][A-Za-z0-9_-]*)=(?:\"([^\"]*)\"|'([^']*)'|(\\S+))")]
    private static partial Regex MetadataPair();

    private static TestCase? PrecedingDirectives(string[] lines, int declarationIndex)
    {
        string[] tags = [];
        string? owner = null, requirement = null, expectedError = null, skipReason = null, xfailReason = null;
        int? timeoutMs = null;
        var discovered = false;

        for (var index = declarationIndex - 1; index >= 0; index--)
        {
            var line = lines[index];

            if (
                line.Trim().Length == 0
                || !line
                    .TrimStart()
                    .StartsWith('\'')
            )
            {
                break;
            }

            var directive = DirectiveLine().Match(line);

            if (!directive.Success)
            {
                var rdTest = RubberduckTestMethodLine().Match(line);

                if (rdTest.Success)
                {
                    discovered = true;
                    var category = ExtractRubberduckArg(rdTest.Groups["rest"].Value);

                    if (
                        !string.IsNullOrEmpty(category)
                        && !tags.Any(t => t.Equals(category, StringComparison.OrdinalIgnoreCase))
                    )
                    {
                        tags = [.. tags, category];
                    }

                    continue;
                }

                var rdIgnore = RubberduckIgnoreTestLine().Match(line);

                if (rdIgnore.Success && skipReason is null)
                {
                    skipReason = ExtractRubberduckArg(rdIgnore.Groups["rest"].Value) ?? "Ignored via @IgnoreTest";
                }

                continue;
            }

            discovered = true;
            var suffix = directive.Groups["suffix"].Value.ToLowerInvariant();
            var rest = directive.Groups["rest"].Value;

            // ` -- anything after` is the author's own aside, never metadata.
            var aside = Regex.Match(rest, @"\s--");

            if (aside.Success)
            {
                rest = rest[..aside.Index];
            }

            var consumed = new List<(int Start, int End)>();

            foreach (Match pair in MetadataPair().Matches(rest))
            {
                consumed.Add((pair.Index, pair.Index + pair.Length));
                var key = pair.Groups[1].Value.ToLowerInvariant();
                var value = pair.Groups[2].Success
                    ? pair.Groups[2].Value
                    : pair.Groups[3].Success ? pair.Groups[3].Value : pair.Groups[4].Value;

                switch (key)
                {
                    case "tags":
                        {
                            var parsed = value.Split(
                                [',', ' '],
                                StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries
                            );

                            if (tags.Length == 0)
                            {
                                tags = parsed;
                            }

                            else if (parsed.Length > 0)
                            {
                                var merged = new List<string>(tags);

                                foreach (var tag in parsed)
                                {
                                    if (!merged.Contains(tag, StringComparer.OrdinalIgnoreCase))
                                    {
                                        merged.Add(tag);
                                    }
                                }

                                tags = [.. merged];
                            }

                            break;
                        }

                    case "owner":
                        owner = value;
                        break;

                    case "requirement" or "req":
                        requirement = value;
                        break;

                    case "timeout" or "timeoutms":
                        timeoutMs = ParseTimeout(value);
                        break;

                    case "expected-error" or "expectederror":
                        expectedError = value;
                        break;

                    case "reason":
                        if (suffix == "skip")
                        {
                            skipReason = value;
                        }

                        if (suffix == "xfail")
                        {
                            xfailReason = value;
                        }

                        break;
                }
            }

            // A bare `expected-error` token between the pairs means "any error will do".
            var leftovers = new StringBuilder(rest);

            for (var backward = consumed.Count - 1; backward >= 0; backward--)
            {
                leftovers.Remove(consumed[backward].Start, consumed[backward].End - consumed[backward].Start);
            }

            foreach (var token in leftovers
                .ToString()
                .Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                if (
                    token.Equals("expected-error", StringComparison.OrdinalIgnoreCase)
                    || token.Equals("expectederror", StringComparison.OrdinalIgnoreCase)
                )
                {
                    expectedError = "any";
                }
            }

            if (suffix == "skip" && skipReason is null)
            {
                skipReason = string.Empty;
            }

            if (suffix == "xfail" && xfailReason is null)
            {
                xfailReason = string.Empty;
            }
        }

        return discovered
            ? new TestCase(
                string.Empty,
                string.Empty,
                string.Empty,
                0,
                tags,
                owner,
                requirement,
                timeoutMs,
                expectedError,
                skipReason,
                xfailReason
            )
            : null;
    }

    private static string? ExtractRubberduckArg(string rest)
    {
        var trimmed = rest.Trim();

        if (trimmed.Length == 0)
        {
            return null;
        }

        var match = RubberduckOptionalArg().Match(trimmed);

        if (!match.Success)
        {
            return null;
        }

        var raw = match.Groups["quoted"].Success
            ? match.Groups["quoted"].Value.Replace("\"\"", "\"", StringComparison.Ordinal)
            : match.Groups["bare"].Success
                ? match.Groups["bare"].Value.Replace("\"\"", "\"", StringComparison.Ordinal)
                : match.Groups["unquoted"].Value.Trim();
        var value = raw.Trim();
        return value.Length > 0 ? value : null;
    }

    private static int? ParseTimeout(string value)
    {
        var text = value
            .Trim()
            .ToLowerInvariant();
        var multiplier = 1;

        if (text.EndsWith("ms", StringComparison.Ordinal))
        {
            text = text[..^2];
        }

        else if (text.EndsWith('s'))
        {
            text = text[..^1];
            multiplier = 1000;
        }

        if (!long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var parsed) || parsed <= 0)
        {
            return null;
        }

        var scaled = parsed * multiplier;
        return scaled > 0 && scaled <= int.MaxValue ? (int)scaled : null;
    }

    // ---------------------------------------------------------------- support module

    /// <summary>"missing", "outdated" or "installed": whether XlideAssert is in the project as shipped.</summary>
    internal static string SupportState(DispatchObject project)
    {
        using var components = project.GetObject("VBComponents");
        using var installed = Find(components, AssertModuleName);

        if (installed is null)
        {
            return "missing";
        }

        using var code = installed.GetObject("CodeModule");
        var lineCount = code?.GetInt32("CountOfLines") ?? 0;
        var held = lineCount > 0 ? code!.CallToString("Lines", 1, lineCount) : string.Empty;
        return SupportStateOf(held);
    }

    /// <summary>
    /// The support verdict from the module's TEXT alone, so a caller already holding sources -
    /// the analysis snapshot observer - never reads a module of its own. Null means missing.
    ///
    /// TWO COMPARISONS, and the first one is why the second is safe.
    ///
    /// The body is compared case-INSENSITIVELY, because VBA re-cases identifiers PROJECT-WIDE
    /// to the latest declaration: a module elsewhere declaring `number` turns this module's
    /// `Err.Number` into `Err.number` without an edit here, and byte equality then cried
    /// outdated over text the developer never touched.
    ///
    /// But folding case is also how a revision that CHANGES ONLY CASE hides: revision 2 fixed
    /// the parameters that were re-casing the developer's project, and against a folded compare
    /// it reads identical to revision 1 - the gate says installed and the fix never reaches a
    /// workbook that already has the module, silently (xlide_vscode's own port of this, filed
    /// as xlide_vbide#3, 2026-08-20). So the REVISION STAMP is compared first and verbatim: a
    /// comment VBA never rewrites, which both products spell the same way.
    /// </summary>
    internal static string SupportStateOf(string? held) => AssertSupport.SupportStateOf(held, AssertModuleSource);

    /// <summary>
    /// Writes XlideAssert into the project, replacing an out-of-date copy while preserving any
    /// comment or annotation front-matter above the generated revision banner. This is a REAL
    /// module the developer's tests compile against, so it is installed once and saved with
    /// the workbook, not injected per run the way the runner is.
    /// </summary>
    internal static string InstallSupport(DispatchObject project)
    {
        using var components = project.GetObject("VBComponents");

        if (components is null)
        {
            return "the project would not answer its components";
        }

        using var existing = Find(components, AssertModuleName);

        if (existing is not null)
        {
            using var code = existing.GetObject("CodeModule");

            if (code is null)
            {
                return "the support module has no code module";
            }

            var lineCount = code.GetInt32("CountOfLines");
            var existingSource = lineCount > 0 ? code.CallToString("Lines", 1, lineCount) : string.Empty;
            var toWrite = AssertSupport.MergeFrontMatter(existingSource, AssertModuleSource);
            WriteCleanModuleBody(code, toWrite);
            return "installed";
        }

        using var component = components.CallObject("Add", StandardModule);

        if (component is null)
        {
            return "the project would not accept the support module";
        }

        component.SetString("Name", AssertModuleName);
        using var fresh = component.GetObject("CodeModule");

        if (fresh is not null)
        {
            WriteCleanModuleBody(fresh, AssertModuleSource);
        }

        return "installed";
    }

    private static DispatchObject? Find(DispatchObject? components, string name) =>
        components?.FirstItemMatching(
            candidate => string.Equals(candidate.GetString("Name"), name, StringComparison.OrdinalIgnoreCase)
        );

    // ---------------------------------------------------------------- codegen

    /// <summary>Full-unicode VBA identifier, the same gate the sibling product applies before codegen.</summary>
    [GeneratedRegex(@"^[\p{L}_][\p{L}\p{M}\p{N}_]*$")]
    private static partial Regex VbaIdentifier();

    internal static string? IdentifierComplaint(IEnumerable<TestCase> tests)
    {
        foreach (var test in tests)
        {
            if (!VbaIdentifier().IsMatch(test.Module) || !VbaIdentifier().IsMatch(test.Procedure))
            {
                return $"'{test.Id}' is not a name the generated runner can spell; rename the module or procedure.";
            }
        }

        return null;
    }

    /// <summary>The per-run runner: one entry point answering one JSON object per call.</summary>
    internal static string BuildRunnerModule(IReadOnlyList<TestCase> tests)
    {
        const int ChunkSize = 100;
        var chunks = new List<List<TestCase>>();

        for (var i = 0; i < tests.Count; i += ChunkSize)
        {
            var count = Math.Min(ChunkSize, tests.Count - i);
            var chunk = new List<TestCase>(count);

            for (var j = 0; j < count; j++)
            {
                chunk.Add(tests[i + j]);
            }

            chunks.Add(chunk);
        }

        var body = new StringBuilder();
        body.Append("Option Explicit\r\n\r\n");
        body.Append($"Public Function {RunnerProcedureName}(ByVal testId As String) As String\r\n");
        body.Append($"    {AssertModuleName}.ResetTestState\r\n");
        body.Append("    On Error GoTo Caught\r\n");
        body.Append("    Dim ran As Boolean\r\n");

        for (var c = 0; c < chunks.Count; c++)
        {
            body.Append($"    If Not ran Then ran = XlideRunChunk{c}(testId)\r\n");
        }

        body.Append("    If Not ran Then\r\n");
        body.Append(
            $"        {RunnerProcedureName} = FailureJson(5, \"XLIDE.TestRunner\", \"Unknown XLIDE test: \" & testId)\r\n"
        );
        body.Append("        Exit Function\r\n");
        body.Append("    End If\r\n");
        body.Append("    On Error GoTo 0\r\n");
        body.Append($"    If Len({AssertModuleName}.LastFailureMessage()) > 0 Then\r\n");
        body.Append(
            $"        {RunnerProcedureName} = FailureJson({AssertModuleName}.AssertionErrorNumber(), \"XLIDE.Assert\", {AssertModuleName}.LastFailureMessage())\r\n"
        );
        body.Append("    Else\r\n");
        body.Append(
            $"        {RunnerProcedureName} = \"{{\"\"outcome\"\":\"\"passed\"\",\"\"output\"\":\" & {AssertModuleName}.OutputJson() & \"}}\"\r\n"
        );
        body.Append("    End If\r\n");
        body.Append("    Exit Function\r\n");
        body.Append("Caught:\r\n");
        body.Append("    Dim actualNumber As Long\r\n");
        body.Append("    Dim actualSource As String\r\n");
        body.Append("    Dim actualDescription As String\r\n");
        body.Append("    actualNumber = Err.Number\r\n");
        body.Append("    actualSource = Err.Source\r\n");
        body.Append("    actualDescription = Err.Description\r\n");
        body.Append("    On Error GoTo 0\r\n");
        body.Append($"    {RunnerProcedureName} = FailureJson(actualNumber, actualSource, actualDescription)\r\n");
        body.Append("End Function\r\n\r\n");

        for (var c = 0; c < chunks.Count; c++)
        {
            body.Append($"Private Function XlideRunChunk{c}(ByVal testId As String) As Boolean\r\n");
            body.Append("    Select Case testId\r\n");

            foreach (var test in chunks[c])
            {
                body.Append($"        Case \"{test.Id.Replace("\"", "\"\"", StringComparison.Ordinal)}\"\r\n");
                body.Append($"            Call {test.Module}.{test.Procedure}\r\n");
                body.Append("            XlideRunChunk" + c + " = True\r\n");
            }

            body.Append("    End Select\r\n");
            body.Append("End Function\r\n\r\n");
        }

        body.Append(
            "Private Function FailureJson(ByVal Number As Long, ByVal Source As String, ByVal Message As String) As String\r\n"
        );
        body.Append(
            $"    FailureJson = \"{{\"\"outcome\"\":\"\"failed\"\",\"\"number\"\":\" & CStr(Number) & \",\"\"source\"\":\"\"\" & JsonEscape(Source) & \"\"\",\"\"message\"\":\"\"\" & JsonEscape(Message) & \"\"\",\"\"output\"\":\" & {AssertModuleName}.OutputJson() & \"}}\"\r\n"
        );
        body.Append("End Function\r\n\r\n");
        body.Append(JsonEscapeFunction);
        return body.ToString();
    }

    /// <summary>
    /// The dispatcher Assert.Throws runs its target through: every public zero-argument Sub in
    /// every standard module, direct-called inside one execution context so an error crosses
    /// back as recorded state rather than as a host modal. Keys and lookups are lower-cased in
    /// the generated code so the matching does not depend on the module's Option Compare, which
    /// is not this product's to choose in every host. Chunked at 100 targets a procedure, under
    /// VBA's compiled-procedure cap.
    /// </summary>
    internal static string BuildDispatchModule(IReadOnlyList<(string Name, string Source)> modules)
    {
        var targets = new List<(string Module, string Procedure)>();

        foreach (var (name, source) in modules)
        {
            foreach (var line in source
                .Replace("\r\n", "\n", StringComparison.Ordinal)
                .Split('\n'))
            {
                var declaration = ProcedureDeclaration().Match(line);

                if (
                    declaration.Success
                    && !declaration.Groups["access"].Value.Contains("Private", StringComparison.OrdinalIgnoreCase)
                    && !declaration.Groups["access"].Value.Contains("Friend", StringComparison.OrdinalIgnoreCase)
                    && VbaIdentifier().IsMatch(name)
                    && VbaIdentifier().IsMatch(declaration.Groups["name"].Value)
                )
                {
                    targets.Add((name, declaration.Groups["name"].Value));
                }
            }
        }

        var bareCounts = targets
            .GroupBy(one => one.Procedure, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.Count(), StringComparer.OrdinalIgnoreCase);

        var body = new StringBuilder();
        // NO OPTION COMPARE OF ITS OWN, and this is not tidying up.
        //
        // ACCESS WRITES ONE ALREADY: a module created through the object model there opens
        // `Option Compare Database` before a line of this reaches it, and AddFromString appends
        // after it. Declaring a second one put two Option Compare statements in one module, which
        // does not compile - and a VBA project that does not compile resolves NOTHING, so
        // `Application.Run` answered "cannot find the procedure" for every name in the database:
        // the generated runner, and the developer's own untouched functions with it. That is what
        // stopped the test runner from ever running a test in Access (2026-09-06), and it read as
        // a fault in the injected module because the injected module was what had just changed.
        //
        // The case-insensitive matching Option Compare Text was here for is done in the code
        // below instead, which holds whatever the host prepends.
        body.Append("Option Explicit\r\n\r\n");
        body.Append("' Generated for one XLIDE test run; removed when the run ends.\r\n");
        body.Append("Public Sub XlideInvokeTarget(ByVal MacroName As String)\r\n");
        body.Append("    On Error GoTo Caught\r\n");
        body.Append($"    {AssertModuleName}.RecordTargetOutcome 0, vbNullString, vbNullString\r\n");
        body.Append("    Dim targetKey As String\r\n");
        body.Append("    Dim bangPos As Long\r\n");
        body.Append("    targetKey = LCase$(Trim$(MacroName))\r\n");
        body.Append("    bangPos = InStrRev(targetKey, \"!\")\r\n");
        body.Append("    If bangPos > 0 Then targetKey = Mid$(targetKey, bangPos + 1)\r\n");

        const int chunkSize = 100;
        var chunks = (targets.Count + chunkSize - 1) / chunkSize;

        for (var chunk = 0; chunk < Math.Max(1, chunks); chunk++)
        {
            body.Append($"    If XlideDispatch{chunk}(targetKey) Then Exit Sub\r\n");
        }

        body.Append("    Err.Raise 5, \"XLIDE.TestDispatch\", \"Unknown test target: \" & MacroName\r\n");
        body.Append("    Exit Sub\r\n");
        body.Append("Caught:\r\n");
        body.Append($"    {AssertModuleName}.RecordTargetOutcome Err.Number, Err.Source, Err.Description\r\n");
        body.Append("End Sub\r\n");

        for (var chunk = 0; chunk < Math.Max(1, chunks); chunk++)
        {
            body.Append($"\r\nPrivate Function XlideDispatch{chunk}(ByVal targetKey As String) As Boolean\r\n");
            body.Append($"    XlideDispatch{chunk} = True\r\n");
            body.Append("    Select Case targetKey\r\n");

            foreach (var (module, procedure) in targets
                .Skip(chunk * chunkSize)
                .Take(chunkSize))
            {
                // Lower case on both sides: the key is lower-cased before the comparison, so the
                // labels have to be too, and neither depends on the module's Option Compare.
                var keys = $"\"{module.ToLowerInvariant()}.{procedure.ToLowerInvariant()}\"";

                if (bareCounts[procedure] == 1)
                {
                    keys += $", \"{procedure.ToLowerInvariant()}\"";
                }

                body.Append($"        Case {keys}\r\n");
                body.Append($"            {module}.{procedure}\r\n");
            }

            body.Append("        Case Else\r\n");
            body.Append($"            XlideDispatch{chunk} = False\r\n");
            body.Append("    End Select\r\n");
            body.Append("End Function\r\n");
        }

        return body.ToString();
    }

    private const string JsonEscapeFunction = "Private Function JsonEscape(ByVal Value As String) As String\r\n"
        + "    Dim escaped As String\r\n"
        + "    Dim asciiCode As Long\r\n"
        + "    escaped = Replace(Value, Chr$(92), Chr$(92) & Chr$(92))\r\n"
        + "    escaped = Replace(escaped, Chr$(34), Chr$(92) & Chr$(34))\r\n"
        + "    escaped = Replace(escaped, vbCrLf, Chr$(92) & \"n\")\r\n"
        + "    escaped = Replace(escaped, vbCr, Chr$(92) & \"n\")\r\n"
        + "    escaped = Replace(escaped, vbLf, Chr$(92) & \"n\")\r\n"
        + "    escaped = Replace(escaped, vbTab, Chr$(92) & \"t\")\r\n"
        + "    escaped = Replace(escaped, Chr$(8), Chr$(92) & \"b\")\r\n"
        + "    escaped = Replace(escaped, Chr$(12), Chr$(92) & \"f\")\r\n"
        + "    For asciiCode = 0 To 31\r\n"
        + "        If asciiCode <> 8 And asciiCode <> 9 And asciiCode <> 10 And asciiCode <> 12 And asciiCode <> 13 Then\r\n"
        + "            If InStr(1, escaped, Chr$(asciiCode), vbBinaryCompare) > 0 Then\r\n"
        + "                escaped = Replace(escaped, Chr$(asciiCode), Chr$(92) & \"u00\" & Right$(\"0\" & Hex$(asciiCode), 2), 1, -1, vbBinaryCompare)\r\n"
        + "            End If\r\n"
        + "        End If\r\n"
        + "    Next asciiCode\r\n"
        + "    JsonEscape = escaped\r\n"
        + "End Function\r\n";

    // ---------------------------------------------------------------- execution

    /// <summary>
    /// Runs the selected tests in the live project, one Application.Run per test, reporting
    /// each result through <paramref name="landed"/> the moment it exists. The runner and the
    /// dispatcher are injected for the run and removed in the finally; XlideAssert stays,
    /// because the developer's tests compile against it.
    /// </summary>
    internal static List<TestResult> Run(
        DispatchObject project,
        IReadOnlyList<(string Name, string Source)> modules,
        IReadOnlyList<TestCase> discovered,
        Selection selection,
        bool failFast,
        Action<string> starting,
        Action<TestResult> landed,
        Func<IDisposable>? holdPanes = null
    )
    {
        var results = new List<TestResult>();
        var chosen = discovered
            .Where(test => Selected(test, selection))
            .ToList();

        // Skips never reach the host, and land first so the panel says why at once.
        foreach (var skip in chosen.Where(one => one.SkipReason is not null))
        {
            var row = Resolve(
                skip,
                "skipped",
                skip.SkipReason is { Length: > 0 } why ? why : "Skipped by its directive.",
                0,
                []
            );
            results.Add(row);
            landed(row);
        }

        var runnable = chosen
            .Where(one => one.SkipReason is null)
            .ToList();

        if (runnable.Count == 0)
        {
            return results;
        }

        if (IdentifierComplaint(runnable) is { } complaint)
        {
            foreach (var test in runnable)
            {
                var row = Resolve(test, "error", complaint, 0, []);
                results.Add(row);
                landed(row);
            }

            return results;
        }

        var runnerName =
            $"{RunnerModulePrefix}{Environment.TickCount64.ToString("x", CultureInfo.InvariantCulture).PadLeft(8, '0')[^8..]}";

        try
        {
            // THE PROJECT IS LET GO OF BEFORE ANYTHING IS CALLED. Staging used to hold a live
            // VBComponents reference for the whole run, all the way through Application.Run, and
            // in Access that is the difference between a module the host will run and one it
            // insists it cannot find: staged through the api door, where every reference is
            // released when the request ends, the byte-for-byte identical module runs. So the
            // staging gets its own scope and the teardown asks the project again.
            using (var staging = project.GetObject("VBComponents"))
            {
                if (staging is null)
                {
                    throw new InvalidOperationException("The project would not answer its components.");
                }

                RemoveGeneratedRunModules(staging, holdPanes);
                AddModule(staging, runnerName, BuildRunnerModule(runnable), holdPanes);
                AddModule(staging, DispatchModuleName, BuildDispatchModule(modules), holdPanes);

                // WHAT WAS STAGED, READ BACK, because the host's refusal names a PROCEDURE and so
                // reads identically whether the module never took its code, the name did not stick,
                // or the project will not compile. Access said "cannot find the procedure
                // 'XlideRunTest'" for a module that was there, and the log could not tell which of
                // the three it was (2026-09-06).
                Log.Verbose(
                    $"tests: staged {runnerName} ({StagedLineCount(staging, runnerName)} lines) and {DispatchModuleName} ({StagedLineCount(staging, DispatchModuleName)} lines)"
                );
            }

            using var application = HostApplication.Find()
                ?? throw new InvalidOperationException("The host application could not be reached.");

            var target = Engine.HostApp.RunTarget(SafeFileName(project), runnerName, RunnerProcedureName);

            var stopped = false;

            /*
             * A REFUSAL IS ABOUT THE PROJECT, NOT ABOUT ONE TEST, so it stops the run.
             *
             * The generated runner wraps every test and hands back JSON, so a test that raises a
             * runtime error comes back as a RESULT. A throw out of Application.Run is the
             * dispatcher itself refusing to be invoked - a compile error somewhere in the project,
             * macros disabled, the developer having pressed Reset - and none of those get better
             * for the next test. Walking on cost 36 seconds per test behind a dialog the guard
             * kept dismissing, and the run never returned at all: the pane was left with a row
             * reading "running" for ever and every later run refused as already in flight.
             */
            string? refusal = null;

            foreach (var test in runnable)
            {
                if (refusal is not null)
                {
                    var untouched = Resolve(
                        test,
                        "error",
                        $"Not run: the project would not run anything. {refusal}",
                        0,
                        []
                    );
                    results.Add(untouched);
                    landed(untouched);
                    continue;
                }

                if (stopped)
                {
                    var held = Resolve(test, "skipped", "Not run because fail-fast stopped the run.", 0, []);
                    results.Add(held);
                    landed(held);
                    continue;
                }

                starting(test.Id);
                var watch = System.Diagnostics.Stopwatch.StartNew();
                TestResult row;

                try
                {
                    var answer = application.CallToString("Run", target, test.Id);
                    watch.Stop();
                    row = FromRunnerJson(test, answer, watch.Elapsed.TotalMilliseconds);
                }

                catch (Exception ex)
                {
                    watch.Stop();

                    // Run itself refused: a compile error in the project, macros disabled, or
                    // the developer pressed Reset mid-test. The editor's message is the answer -
                    // and when it has none of its own, the CONDITION is named instead, because
                    // "Unexpected HRESULT has been returned from a call to a COM component" is
                    // what this reads as against a project that will not compile, and that
                    // sentence has never helped anyone.
                    var said = ex.Message.Trim();
                    refusal = said.Contains("HRESULT", StringComparison.Ordinal)
                        ? "VBA runs nothing while any module in the project has a compile error - "
                            + "compile it and look at what the editor stops on."
                        : said;
                    row = Resolve(test, "error", refusal, watch.Elapsed.TotalMilliseconds, []);
                }

                results.Add(row);
                landed(row);

                if (failFast && row.Status is "failed" or "error" or "xpass")
                {
                    stopped = true;
                }
            }
        }

        finally
        {
            try
            {
                using var teardown = project.GetObject("VBComponents");

                if (teardown is not null)
                {
                    RemoveGeneratedRunModules(teardown, holdPanes);
                }
            }

            catch (Exception ex)
            {
                Log.Warn($"tests: the generated run modules could not be removed, {ex.Message}");
            }
        }

        return results;
    }

    /// <summary>
    /// Runs ONE test with no trap around it: an error or a breakpoint drops the editor into
    /// its own debugger, exactly as F5 on the Sub would. The call does not return until the
    /// debug session ends, which is the honest shape of debugging.
    /// </summary>
    internal static string DebugTest(DispatchObject project, TestCase test)
    {
        using var application = HostApplication.Find();

        if (application is null)
        {
            return "the host application could not be reached";
        }

        // The developer's OWN procedure, so in Access - where Run takes a bare name and there is
        // no module to qualify it with - two standard modules holding the same procedure name
        // leave the host to pick, which is Access's own rule for every unqualified call in it.
        var target = Engine.HostApp.RunTarget(SafeFileName(project), test.Module, test.Procedure);
        application.Invoke("Run", target);
        return $"ran {test.Id} under the debugger";
    }

    private static bool Selected(TestCase test, Selection selection)
    {
        if (
            selection.Test is { Length: > 0 }
            && !string.Equals(test.Id, selection.Test, StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        if (
            selection.Module is { Length: > 0 }
            && !string.Equals(test.Module, selection.Module, StringComparison.OrdinalIgnoreCase)
        )
        {
            return false;
        }

        return selection.Tags.Length == 0
            || selection.Tags.All(wanted => test.Tags.Contains(wanted, StringComparer.OrdinalIgnoreCase));
    }

    /// <summary>The two-shape runner JSON becomes a result row, with the expected-error and xfail flips applied.</summary>
    internal static TestResult FromRunnerJson(TestCase test, string answer, double durationMs)
    {
        string outcome;
        long number = 0;
        string source = string.Empty, message = string.Empty;
        string[] output = [];

        try
        {
            using var parsed = JsonDocument.Parse(answer);
            var root = parsed.RootElement;

            if (root.ValueKind != JsonValueKind.Object)
            {
                throw new JsonException("Runner result is not a JSON object.");
            }

            outcome = root.TryGetProperty("outcome", out var outcomeValue)
                && outcomeValue.ValueKind == JsonValueKind.String
                ? outcomeValue.GetString() ?? ""
                : "";

            if (root.TryGetProperty("number", out var numberValue) && numberValue.TryGetInt64(out var parsedNumber))
            {
                number = parsedNumber;
            }

            if (root.TryGetProperty("source", out var sourceValue) && sourceValue.ValueKind == JsonValueKind.String)
            {
                source = sourceValue.GetString() ?? string.Empty;
            }

            if (root.TryGetProperty("message", out var messageValue) && messageValue.ValueKind == JsonValueKind.String)
            {
                message = messageValue.GetString() ?? string.Empty;
            }

            if (root.TryGetProperty("output", out var outputValue) && outputValue.ValueKind == JsonValueKind.Array)
            {
                output =
                [
                    .. outputValue
                        .EnumerateArray()
                        .Select(
                            one => one.ValueKind == JsonValueKind.String
                                ? one.GetString() ?? string.Empty
                                : one.GetRawText()
                        )
                ];
            }
        }

        catch (Exception ex) when (ex is JsonException or InvalidOperationException or FormatException)
        {
            return Resolve(
                test,
                "error",
                answer.Length == 0
                    ? "The test answered nothing - it may have been reset mid-run."
                    : $"The runner answered something that is not a result: {Truncate(answer)}",
                durationMs,
                []
            );
        }

        var passed = outcome == "passed";
        var failureText = source == "XLIDE.Assert" || number == 0
            ? message
            : $"VBA error {number} from {source}: {message}";

        // expected-error inverts the verdict before xfail gets its say, in that order.
        if (test.ExpectedError is { Length: > 0 } expected)
        {
            if (passed)
            {
                passed = false;
                failureText = expected == "any"
                    ? "Expected a VBA error, but no error was raised."
                    : $"Expected VBA error {expected}, but no error was raised.";
            }

            else if (string.Equals(source, "XLIDE.Assert", StringComparison.Ordinal))
            {
                failureText = expected == "any"
                    ? $"Expected a VBA error, but an assertion failed: {message}"
                    : $"Expected VBA error {expected}, but an assertion failed: {message}";
            }

            else if (
                expected == "any"
                || (long.TryParse(expected, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var wanted)
                    && number == wanted)
            )
            {
                passed = true;
                failureText = string.Empty;
            }

            else
            {
                failureText = number == 0
                    ? $"Expected VBA error {expected}, but got a failure without a VBA error number: {message}"
                    : $"Expected VBA error {expected}, but got VBA error {number}: {message}";
            }
        }

        if (test.XfailReason is not null)
        {
            return passed
                ? Resolve(
                    test,
                    "xpass",
                    $"Expected failure did not occur{(test.XfailReason.Length > 0 ? $": {test.XfailReason}" : ".")}",
                    durationMs,
                    output
                )
                : Resolve(test, "xfail", failureText, durationMs, output);
        }

        return passed
            ? Resolve(test, "passed", null, durationMs, output)
            : Resolve(test, "failed", failureText, durationMs, output);
    }

    private static string Truncate(string text) => text.Length <= 200 ? text : $"{text[..200]}...";

    private static TestResult Resolve(
        TestCase test,
        string status,
        string? message,
        double durationMs,
        string[] output
    ) => new(test.Id, test.Module, test.Procedure, test.Line, status, message, durationMs, output, test.Tags);

    private static void AddModule(DispatchObject components, string name, string body, Func<IDisposable>? holdPanes)
    {
        // Hold the pane tracker across Add + rename + body write so CodePaneTracker never sees
        // the transient default `ModuleN` name before it is renamed to an ephemeral module (#482).
        using var held = holdPanes?.Invoke();
        using var component = components.CallObject("Add", StandardModule)
            ?? throw new InvalidOperationException($"The project would not accept the {name} module.");

        try
        {
            component.SetString("Name", name);
            using var code = component.GetObject("CodeModule");

            if (code is not null)
            {
                WriteCleanModuleBody(code, body);
            }
        }

        catch
        {
            try
            {
                components.InvokeWithObject("Remove", component);
            }

            catch (Exception)
            {
                // Best-effort cleanup so a failed rename does not orphan ModuleN.
            }

            throw;
        }
    }

    private static void WriteCleanModuleBody(DispatchObject code, string body)
    {
        var preCount = code.GetInt32("CountOfLines");

        if (preCount > 0)
        {
            code.Invoke("DeleteLines", 1, preCount);
        }

        var toWrite = string.Equals(Engine.HostApp.Name, "access", StringComparison.OrdinalIgnoreCase)
            && !body.Contains("Option Compare", StringComparison.OrdinalIgnoreCase)
            ? $"Option Compare Database\r\n{body}"
            : body;
        code.Invoke("AddFromString", toWrite);
    }

    /// <summary>A staged module's line count as the project holds it now, or -1 when it is not there.</summary>
    private static int StagedLineCount(DispatchObject components, string name)
    {
        using var component = Find(components, name);
        using var code = component?.GetObject("CodeModule");
        return code?.GetInt32("CountOfLines") ?? -1;
    }

    /// <summary>
    /// Removes this runner's scaffolding, each Remove under the session's pane-tracker hold when
    /// one is lent: the editor pumps messages inside Remove, and the tracker's hook reading the
    /// panes and the component list out of an editor mid-change is the VBE7 access violation
    /// that every other remove has been held against since 0.15.1 (CodePaneTracker.Hold).
    /// </summary>
    private static void RemoveGeneratedRunModules(DispatchObject components, Func<IDisposable>? holdPanes)
    {
        var count = components.GetInt32("Count");

        for (var i = count; i >= 1; i--)
        {
            using var candidate = components.GetItem(i);
            var name = candidate?.GetString("Name") ?? string.Empty;

            if (candidate is not null && IsRunScaffolding(name))
            {
                using (holdPanes?.Invoke())
                {
                    components.InvokeWithObject("Remove", candidate);
                }
            }
        }
    }

    private static string? SafeFileName(DispatchObject? project)
    {
        // Through the one reader every caller shares, which answers null for an unsaved project
        // rather than throwing, and the document's own name for a Word project that names its
        // save-time temp.
        var full = project is null ? null : Engine.ProjectReader.FileNameOf(project);
        return string.IsNullOrEmpty(full) ? null : Path.GetFileName(full);
    }

    /// <summary>True when the project has left design mode - a test left something running.</summary>
    internal static bool LeftDesignMode(DispatchObject? project)
    {
        try
        {
            return project is not null && project.GetInt32("Mode") != DesignMode;
        }

        catch (Exception)
        {
            return false;
        }
    }
}
