using System.Text.Json;
using System.Text.Json.Serialization;

namespace Xlide.Vbe.Core.Engine;

/// <summary>One module as the add-in reads it out of the editor.</summary>
public sealed record EngineModule(
    [property: JsonPropertyName("moduleName")] string ModuleName,
    [property: JsonPropertyName("source")] string Source,
    [property: JsonPropertyName("type")] string Type,
    /// <summary>
    /// Members the module's text never declares but the host knows are there: a UserForm's
    /// controls, name and type each, read off the designer. The analyzer resolves them and
    /// completion offers their types' members (xlide_vscode#17); absent for every other kind.
    /// </summary>
    [property: JsonPropertyName("implicitMembers")] EngineImplicitMember[]? ImplicitMembers = null,
    /// <summary>
    /// True when the module carries `Attribute VB_PredeclaredId = True`, which gives a class a
    /// default instance and so makes its own name usable as a value: `Ticket.ChangeTest` compiles
    /// against a predeclared class and is `Variable not defined` against a plain one
    /// (xlide_vscode#47).
    ///
    /// THREE STATES, and null is not false. The attribute never appears in a code pane, so it is
    /// read from the document already saved on disk (<see cref="Vba.SavedModules"/>) and a module
    /// the file cannot answer for stays null. A null sent as false would put a red squiggle under
    /// every use of every predeclared singleton in the project.
    /// </summary>
    [property: JsonPropertyName("predeclaredId")] bool? PredeclaredId = null,
    /// <summary>
    /// What a document module's object is - `worksheet`, `chart` or `workbook` in Excel,
    /// `document` in Word - so the analyzer knows the class it derives from. A sheet sent
    /// without it is held only to what a worksheet and a chart share, and a renamed ThisWorkbook
    /// reads as a sheet (member-exists-in-base-class, xlide_vscode 11.1.19). Null, and absent on
    /// the wire, for every other kind and for a document the host could not classify.
    /// </summary>
    [property: JsonPropertyName("documentType")] string? DocumentType = null,
    /// <summary>
    /// `Attribute VB_Exposed`, which decides whether ANOTHER project that references this one
    /// can name the class (#207). Read from the saved file like the default instance, and three
    /// states for the same reason: null is "the file cannot vouch for it", and the engine hides
    /// a class from a referencing project only on a vouched-for false.
    /// </summary>
    [property: JsonPropertyName("exposed")] bool? Exposed = null,
    /// <summary>
    /// Member-level `Attribute &lt;Member&gt;.VB_UserMemId = &lt;id&gt;` metadata (e.g., `0` for the
    /// default member, `-4` for the `For Each` enumerator) read from the saved project or live
    /// annotations so the analyzer recognizes default members and custom enumerators (#497).
    /// </summary>
    [property: JsonPropertyName("userMemIds")] EngineUserMemId[]? UserMemIds = null
);

/// <summary>One member-level `VB_UserMemId` attribute carried on a class module (#497).</summary>
public sealed record EngineUserMemId(
    [property: JsonPropertyName("member")] string Member,
    [property: JsonPropertyName("id")] int Id
);

/// <summary>
/// One reference that is another VBA project rather than a type library: an .xlam, a Word
/// template (#207). Its Public names are usable in the referencing project and are in no type
/// library, so the engine reads them from that project's own seed.
/// </summary>
/// <param name="Name">What the reference calls the project.</param>
/// <param name="ProjectId">
/// That project's id in this session, which is its file's path. Null, and absent on the wire,
/// when the reference gave no path; the engine then knows the project by name only and leaves
/// its names alone.
/// </param>
public sealed record EngineReferenceProject(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("projectId")] string? ProjectId = null
);

/// <summary>One implicit member: the control's name, and the type completion resolves it as.</summary>
public sealed record EngineImplicitMember(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("type")] string Type
);

/// <summary>A finding, with a span in character offsets into the module source.</summary>
public sealed record EngineDiagnostic(
    [property: JsonPropertyName("code")] string? Code,
    [property: JsonPropertyName("message")] string Message,
    [property: JsonPropertyName("severity")] string Severity,
    [property: JsonPropertyName("span")] EngineSpan Span,
    [property: JsonPropertyName("at")] EnginePosition? At = null,
    /// <summary>
    /// How the finding is to be PRESENTED, where the severity does not say it: `unnecessary` is
    /// code the module does not need, which an editor fades rather than underlines. Null for
    /// everything else, and for any engine older than the field.
    /// </summary>
    [property: JsonPropertyName("tag")] string? Tag = null
);

public sealed record EngineSpan(
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End
);

/// <summary>
/// The span as one-based lines and columns, measured by the engine against the text it analysed.
///
/// Null only from an engine older than this field. An offset is meaningless without the text it
/// was counted in, and a request that sends no source leaves the engine to choose between its live
/// copy and its seeded one, a choice the caller cannot see. Converting here from a text the caller
/// merely happened to hold put findings columns away from the words they were about.
/// </summary>
public sealed record EnginePosition(
    [property: JsonPropertyName("startLine")] int StartLine,
    [property: JsonPropertyName("startColumn")] int StartColumn,
    [property: JsonPropertyName("endLine")] int EndLine,
    [property: JsonPropertyName("endColumn")] int EndColumn
);

public sealed record EngineDiagnostics(
    [property: JsonPropertyName("diagnostics")] EngineDiagnostic[] Diagnostics,
    [property: JsonPropertyName("mode")] string? Mode,
    [property: JsonPropertyName("liveHeld")] bool? LiveHeld = null
);

/// <summary>
/// One analyzer rule as `analysis/rules` lists it: its stable code, its words, and the severity
/// moves the analyzer permits. An empty `allowed` is a rule that cannot be changed - most error
/// rules mirror a VBE compile failure and take no override at all.
/// </summary>
public sealed record EngineAnalysisRule(
    [property: JsonPropertyName("code")] string Code,
    [property: JsonPropertyName("title")] string Title,
    [property: JsonPropertyName("category")] string Category,
    [property: JsonPropertyName("defaultSeverity")] string DefaultSeverity,
    [property: JsonPropertyName("allowed")] string[] Allowed,
    [property: JsonPropertyName("suppressionScopes")] string[] SuppressionScopes
);

public sealed record EngineAnalysisRules([property: JsonPropertyName("rules")] EngineAnalysisRule[] Rules);

/// <summary>One completion, in the analyzer's own vocabulary of kinds.</summary>
public sealed record EngineCompletionItem(
    [property: JsonPropertyName("label")] string Label,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("detail")] string? Detail,
    [property: JsonPropertyName("documentation")] string? Documentation,
    [property: JsonPropertyName("insertText")] string? InsertText,
    [property: JsonPropertyName("filterText")] string? FilterText,
    [property: JsonPropertyName("sortText")] string? SortText
);

public sealed record EngineCompletions([property: JsonPropertyName("items")] EngineCompletionItem[] Items);

/// <summary>A resolved hover: the declaration line, plain-text facts, and documentation.</summary>
public sealed record EngineHoverPayload(
    [property: JsonPropertyName("signature")] string Signature,
    [property: JsonPropertyName("details")] string[] Details,
    [property: JsonPropertyName("documentation")] string? Documentation,
    [property: JsonPropertyName("span")] EngineSpan Span
);

public sealed record EngineHover([property: JsonPropertyName("hover")] EngineHoverPayload? Hover);

/// <summary>One parameter slot, its label exactly as it appears in the signature line.</summary>
public sealed record EngineSignatureParameter(
    [property: JsonPropertyName("label")] string Label,
    [property: JsonPropertyName("documentation")] string? Documentation
);

/// <summary>A resolved call tip: the signature line and which parameter is active.</summary>
public sealed record EngineSignatureInfo(
    [property: JsonPropertyName("label")] string Label,
    [property: JsonPropertyName("parameters")] EngineSignatureParameter[] Parameters,
    [property: JsonPropertyName("activeParameter")] int ActiveParameter,
    [property: JsonPropertyName("documentation")] string? Documentation,
    [property: JsonPropertyName("details")] string[]? Details
);

public sealed record EngineSignatureHelp([property: JsonPropertyName("signature")] EngineSignatureInfo? Signature);

/// <summary>A text replacement, offsets into the request's source; an insertion has Start == End.</summary>
public sealed record EngineTextEdit(
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End,
    [property: JsonPropertyName("text")] string Text
);

/// <summary>What Enter should leave behind: edits, and where the caret belongs once they apply.</summary>
public sealed record EngineSmartEnter(
    [property: JsonPropertyName("edits")] EngineTextEdit[] Edits,
    [property: JsonPropertyName("caret")] int? Caret
);

/// <summary>A plain set of edits: canonical casing and loop-iterator sync both answer with one.</summary>
public sealed record EngineTextEdits([property: JsonPropertyName("edits")] EngineTextEdit[] Edits);

/// <summary>
/// One quick fix: what to call it, the finding it answers, and the edits that apply it.
/// </summary>
public sealed record EngineCodeAction(
    [property: JsonPropertyName("title")] string Title,
    [property: JsonPropertyName("isPreferred")] bool? IsPreferred,
    [property: JsonPropertyName("code")] string? Code,
    [property: JsonPropertyName("span")] EngineSpan Span,
    [property: JsonPropertyName("edits")] EngineTextEdit[] Edits,
    /// <summary>
    /// A fix the HOST carries out rather than one the surface applies, with `edits` empty.
    /// Adding a type library reference writes a record into the project, which no edit to a
    /// module can do, so the engine names the action and the add-in performs it.
    /// </summary>
    [property: JsonPropertyName("command")] string? Command = null,
    /// <summary>The command's arguments, in the order the add-in's handler reads them.</summary>
    [property: JsonPropertyName("arguments")] string[]? Arguments = null,
    /// <summary>
    /// Why the engine withholds this fix, when it does: it tried the fix on a copy of the text
    /// and the copy had an error the module does not have (#187). Null on a fix to offer.
    /// </summary>
    [property: JsonPropertyName("refused")] string? Refused = null
);

/// <summary>The quick fixes offered over a span.</summary>
public sealed record EngineCodeActions([property: JsonPropertyName("actions")] EngineCodeAction[] Actions);

/// <summary>
/// One refactoring the lightbulb would offer, asked of the engine before it is offered
/// (textDocument/refactorings). Which fields travel depends on the kind: an offset for the caret
/// ones, a span for Extract Variable, lines for Extract Method, a name for Encapsulate Field and
/// Implement Interface. Fields a kind does not use stay off the wire.
/// </summary>
public sealed record EngineRefactorCandidate(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("offset"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? Offset = null,
    [property: JsonPropertyName("startOffset"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? StartOffset = null,
    [property: JsonPropertyName("endOffset"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? EndOffset = null,
    [property: JsonPropertyName("startLine"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? StartLine = null,
    [property: JsonPropertyName("endLine"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] int? EndLine = null,
    [property: JsonPropertyName("fieldName"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? FieldName = null,
    [property: JsonPropertyName("interfaceName"), JsonIgnore(
        Condition = JsonIgnoreCondition.WhenWritingNull
    )] string? InterfaceName = null
)
{
    /// <summary>The most one caret raises; the engine answers no more than this either.</summary>
    public const int Most = 16;

    /// <summary>
    /// A page's candidates, checked at the boundary before they are relayed: a known kind, and the
    /// fields that kind needs, in range. All or nothing - the verdicts come back by position, so a
    /// candidate dropped from the middle would pair every later verdict with the wrong entry.
    /// </summary>
    public static bool TryReadAll(JsonElement array, out EngineRefactorCandidate[] candidates)
    {
        candidates = [];

        if (array.ValueKind != JsonValueKind.Array || array.GetArrayLength() > Most)
        {
            return false;
        }

        var read = new List<EngineRefactorCandidate>(array.GetArrayLength());

        foreach (var element in array.EnumerateArray())
        {
            if (TryRead(element) is not { } candidate)
            {
                return false;
            }

            read.Add(candidate);
        }

        candidates = [.. read];
        return true;
    }

    private static EngineRefactorCandidate? TryRead(JsonElement element)
    {
        if (
            element.ValueKind != JsonValueKind.Object
            || !element.TryGetProperty("kind", out var kindElement)
            || kindElement.ValueKind != JsonValueKind.String
        )
        {
            return null;
        }

        var kind = kindElement.GetString();

        switch (kind)
        {
            case "inlineVariable":
            case "introduceParameter":
            case "moveToModule":
                return Whole(element, "offset") is { } offset
                    ? new EngineRefactorCandidate(kind, Offset: offset)
                    : null;

            case "extractVariable":
                return Whole(element, "startOffset") is { } startOffset
                    && Whole(element, "endOffset") is { } endOffset
                    && endOffset >= startOffset
                    ? new EngineRefactorCandidate(kind, StartOffset: startOffset, EndOffset: endOffset)
                    : null;

            case "extractMethod":
                return Whole(element, "startLine") is { } startLine
                    and >= 1 && Whole(element, "endLine") is { } endLine && endLine >= startLine
                        ? new EngineRefactorCandidate(kind, StartLine: startLine, EndLine: endLine)
                        : null;

            case "encapsulateField":
                return Named(element, "fieldName") is { } fieldName
                    ? new EngineRefactorCandidate(kind, FieldName: fieldName)
                    : null;

            case "implementInterface":
                return Named(element, "interfaceName") is { } interfaceName
                    ? new EngineRefactorCandidate(kind, InterfaceName: interfaceName)
                    : null;

            default:
                return null;
        }
    }

    private static int? Whole(JsonElement element, string property) =>
        element.TryGetProperty(property, out var value)
            && value.ValueKind == JsonValueKind.Number
            && value.TryGetInt32(out var number)
            && number >= 0
            ? number
            : null;

    private static string? Named(JsonElement element, string property) =>
        element.TryGetProperty(property, out var value)
            && value.ValueKind == JsonValueKind.String
            && value.GetString() is { Length: > 0 and <= 255 } text
            && !string.IsNullOrWhiteSpace(text)
            ? text
            : null;
}

/// <summary>One candidate's answer: null Refused means the refactoring would go through as asked.</summary>
public sealed record EngineRefactorVerdict(
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>The verdicts for a lightbulb's candidates, in the order they were asked.</summary>
public sealed record EngineRefactorings([property: JsonPropertyName("verdicts")] EngineRefactorVerdict[]? Verdicts);

/// <summary>One module a rename rewrites: its name, what it says afterwards, and how many went.</summary>
public sealed record EngineRenamedModule(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("source")] string Source,
    [property: JsonPropertyName("replaced")] int Replaced
);

/// <summary>
/// The result of a rename: every module it rewrites, whole. Refused says why nothing changed -
/// a rename that cannot reach every use must do none of them.
/// </summary>
public sealed record EngineRename(
    [property: JsonPropertyName("modules")] EngineRenamedModule[] Modules,
    [property: JsonPropertyName("oldName")] string? OldName,
    [property: JsonPropertyName("refused")] string? Refused,
    /// <summary>
    /// Set when what is being renamed is a MODULE rather than a symbol in one. Its name lives on
    /// the component, not in any module's text, so the add-in owns that half.
    /// </summary>
    [property: JsonPropertyName("module")] string? Module = null
);

/// <summary>
/// The result of an Extract Method: the one module it rewrites, whole. Refused says why nothing
/// changed, in the words the surface shows - a refactoring that cannot be made safely must make
/// no part of itself.
/// </summary>
public sealed record EngineExtractMethod(
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("source")] string? Source,
    /// <summary>The new procedure's name, as it was actually created.</summary>
    [property: JsonPropertyName("procedure")] string? Procedure,
    /// <summary>Its header, which is the part a developer checks first.</summary>
    [property: JsonPropertyName("signature")] string? Signature,
    /// <summary>The procedure the statements came out of.</summary>
    [property: JsonPropertyName("from")] string? From,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The result of an Implement Interface: the one class it writes stubs into, whole. Refused says
/// why nothing was written.
/// </summary>
public sealed record EngineImplementInterface(
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("source")] string? Source,
    /// <summary>The interfaces answered, so the surface can say whose members these are.</summary>
    [property: JsonPropertyName("interfaces")] string[]? Interfaces,
    /// <summary>The members written, by the name each stub carries.</summary>
    [property: JsonPropertyName("added")] string[]? Added,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The result of an Encapsulate Field: the one module it rewrites, whole. Refused says why nothing
/// changed.
/// </summary>
public sealed record EngineEncapsulateField(
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("source")] string? Source,
    /// <summary>The name that is now a property.</summary>
    [property: JsonPropertyName("field")] string? Field,
    /// <summary>The private variable it now stands in front of.</summary>
    [property: JsonPropertyName("backingField")] string? BackingField,
    /// <summary>The two members written.</summary>
    [property: JsonPropertyName("accessors")] string[]? Accessors,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The result of an Extract Variable: the one module it rewrites, whole, plus what the analyzer
/// said the expression was. Refused says why nothing changed.
/// </summary>
public sealed record EngineExtractVariable(
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("source")] string? Source,
    [property: JsonPropertyName("variable")] string? Variable,
    /// <summary>The declared type, from the analyzer rather than from a guess.</summary>
    [property: JsonPropertyName("type")] string? Type,
    /// <summary>Whether its assignment needed Set, which is the other half of that answer.</summary>
    [property: JsonPropertyName("isObject")] bool? IsObject,
    [property: JsonPropertyName("expression")] string? Expression,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The result of an Inline Variable: the one module it rewrites, whole, with what the name stood
/// for and how many uses took its place. Refused says why nothing changed.
/// </summary>
public sealed record EngineInlineVariable(
    [property: JsonPropertyName("module")] string? Module,
    [property: JsonPropertyName("source")] string? Source,
    [property: JsonPropertyName("variable")] string? Variable,
    [property: JsonPropertyName("value")] string? Value,
    [property: JsonPropertyName("replaced")] int? Replaced,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The result of a Move to Module: every module it rewrites, whole. Refused says why nothing moved.
/// </summary>
public sealed record EngineMoveToModule(
    [property: JsonPropertyName("modules")] EngineRenamedModule[]? Modules,
    [property: JsonPropertyName("moved")] string? Moved,
    [property: JsonPropertyName("from")] string? From,
    [property: JsonPropertyName("to")] string? To,
    /// <summary>How many qualified call sites were repointed at the new module.</summary>
    [property: JsonPropertyName("requalified")] int? Requalified,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>
/// The result of an Introduce Parameter: every module it rewrites, whole - the procedure's own and
/// everything that calls it. Refused says why nothing changed.
/// </summary>
public sealed record EngineIntroduceParameter(
    [property: JsonPropertyName("modules")] EngineRenamedModule[]? Modules,
    [property: JsonPropertyName("parameter")] string? Parameter,
    [property: JsonPropertyName("type")] string? Type,
    [property: JsonPropertyName("value")] string? Value,
    [property: JsonPropertyName("procedure")] string? Procedure,
    [property: JsonPropertyName("callSites")] int? CallSites,
    [property: JsonPropertyName("refused")] string? Refused
);

/// <summary>One place in a workbook: a module, and a 1-based line and column into its live text.</summary>
public sealed record EngineLocation(
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("length")] int Length,
    /// <summary>The line it sits on, so a module with no tab open can still be listed.</summary>
    [property: JsonPropertyName("preview")] string? Preview = null,
    /// <summary>
    /// What the occurrence does - read, write, or readwrite - classified by the analyzer from
    /// the statement it sits in (xlide_vscode#55). Null where nothing classifies: definitions,
    /// and a type name's occurrences.
    /// </summary>
    [property: JsonPropertyName("kind")] string? Kind = null
);

/// <summary>Where a symbol is declared, or everywhere it is used. Never crosses a workbook.</summary>
public sealed record EngineLocations([property: JsonPropertyName("locations")] EngineLocation[] Locations);

/// <summary>
/// One coloured span. The type is the analyzer's vocabulary - class, enum, struct, type,
/// variable - and the only modifier used is defaultLibrary, which marks a host global.
/// </summary>
public sealed record EngineSemanticToken(
    [property: JsonPropertyName("start")] int Start,
    [property: JsonPropertyName("end")] int End,
    [property: JsonPropertyName("type")] string Type,
    [property: JsonPropertyName("modifiers")] string[]? Modifiers
);

/// <summary>A module's colouring, in position order.</summary>
public sealed record EngineSemanticTokens([property: JsonPropertyName("tokens")] EngineSemanticToken[] Tokens);

/// <summary>One symbol in a module's outline, with optional end line, visibility, detail, and child symbols.</summary>
public sealed record EngineOutlineProcedure(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("kind")] string Kind,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("endLine")] int? EndLine = null,
    [property: JsonPropertyName("visibility")] string? Visibility = null,
    [property: JsonPropertyName("detail")] string? Detail = null,
    [property: JsonPropertyName("children")] EngineOutlineProcedure[]? Children = null
);

/// <summary>A module's procedures and full symbol tree, in declaration order.</summary>
public sealed record EngineOutline(
    [property: JsonPropertyName("procedures")] EngineOutlineProcedure[] Procedures,
    [property: JsonPropertyName("symbols")] EngineOutlineProcedure[]? Symbols = null
);

/// <summary>One event an object raises, with its parameters as a handler declares them (#101).</summary>
public sealed record EngineCodeObjectEvent(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("params")] string Params
);

/// <summary>One object of the code window's Object list: the name its handlers take, its events,
/// and the one whose handler a pick of the object itself writes.</summary>
public sealed record EngineCodeObject(
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("events")] EngineCodeObjectEvent[] Events,
    [property: JsonPropertyName("defaultEvent")] string? DefaultEvent = null
);

/// <summary>The objects a module can handle events of.</summary>
public sealed record EngineCodeObjects([property: JsonPropertyName("objects")] EngineCodeObject[] Objects);

/// <summary>
/// One search hit: where it starts, the line it starts on for the results list, where it ends
/// (a match can span lines; the end column is the one after its last character), the text it
/// matched with <c>\n</c> for each line end, and - when a replacement was asked for - what
/// this match becomes, with a pattern's groups already worked out by the engine.
/// </summary>
public sealed record EngineSearchMatch(
    [property: JsonPropertyName("projectId")] string ProjectId,
    [property: JsonPropertyName("module")] string Module,
    [property: JsonPropertyName("line")] int Line,
    [property: JsonPropertyName("column")] int Column,
    [property: JsonPropertyName("length")] int Length,
    [property: JsonPropertyName("preview")] string Preview,
    [property: JsonPropertyName("endLine")] int EndLine = 0,
    [property: JsonPropertyName("endColumn")] int EndColumn = 0,
    [property: JsonPropertyName("matched")] string? Matched = null,
    [property: JsonPropertyName("replacement")] string? Replacement = null
);

/// <summary>
/// What a workspace search found; truncated says the limit spoke, not the text, and invalid
/// says the query was asked as a pattern and does not parse as one.
/// </summary>
public sealed record EngineSearchResult(
    [property: JsonPropertyName("matches")] EngineSearchMatch[] Matches,
    [property: JsonPropertyName("truncated")] bool Truncated,
    [property: JsonPropertyName("invalid")] bool Invalid = false
);

/// <summary>
/// What opening a project taught the engine: how many modules, and the project's own words -
/// names that denote types and names that denote procedures, for the surface's tokenizer.
/// </summary>
public sealed record EngineProjectOpened(
    [property: JsonPropertyName("modules")] int Modules,
    [property: JsonPropertyName("types")] string[] Types,
    [property: JsonPropertyName("procedures")] string[] Procedures
);

/// <summary>
/// Serialisation for the engine protocol.
///
/// Every type is registered on a source-generated context because the add-in is compiled ahead of
/// time, where reflection-based serialisation cannot be used at all. Adding a type to the protocol
/// means adding it here, and forgetting to shows up as a run-time failure rather than a build one.
/// </summary>
[JsonSourceGenerationOptions(
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
)]
[JsonSerializable(typeof(EngineModule))]
[JsonSerializable(typeof(EngineModule[]))]
[JsonSerializable(typeof(EngineImplicitMember))]
[JsonSerializable(typeof(EngineImplicitMember[]))]
[JsonSerializable(typeof(EngineUserMemId))]
[JsonSerializable(typeof(EngineUserMemId[]))]
[JsonSerializable(typeof(EngineDiagnostic))]
[JsonSerializable(typeof(EngineDiagnostics))]
[JsonSerializable(typeof(EngineAnalysisRule))]
[JsonSerializable(typeof(EngineAnalysisRules))]
// Severity overrides ride the request dictionary boxed, like the booleans above.
[JsonSerializable(typeof(IReadOnlyDictionary<string, string>))]
[JsonSerializable(typeof(Dictionary<string, string>))]
[JsonSerializable(typeof(EngineSpan))]
[JsonSerializable(typeof(EnginePosition))]
[JsonSerializable(typeof(EngineCompletionItem))]
[JsonSerializable(typeof(EngineCompletions))]
[JsonSerializable(typeof(EngineHoverPayload))]
[JsonSerializable(typeof(EngineHover))]
[JsonSerializable(typeof(EngineSignatureParameter))]
[JsonSerializable(typeof(EngineSignatureInfo))]
[JsonSerializable(typeof(EngineSignatureHelp))]
[JsonSerializable(typeof(EngineTextEdit))]
[JsonSerializable(typeof(EngineTextEdit[]))]
[JsonSerializable(typeof(EngineSmartEnter))]
[JsonSerializable(typeof(EngineTextEdits))]
[JsonSerializable(typeof(EngineCodeAction))]
[JsonSerializable(typeof(EngineCodeActions))]
// The lightbulb's candidates ride a request dictionary boxed, like the booleans below, so the
// array's own type has to be named or it fails at run time on the first caret move.
[JsonSerializable(typeof(EngineRefactorCandidate))]
[JsonSerializable(typeof(EngineRefactorCandidate[]))]
[JsonSerializable(typeof(EngineRefactorVerdict))]
[JsonSerializable(typeof(EngineRefactorings))]
[JsonSerializable(typeof(EngineSemanticToken))]
[JsonSerializable(typeof(EngineSemanticTokens))]
[JsonSerializable(typeof(EngineRenamedModule))]
[JsonSerializable(typeof(EngineRename))]
[JsonSerializable(typeof(EngineExtractMethod))]
[JsonSerializable(typeof(EngineImplementInterface))]
[JsonSerializable(typeof(EngineEncapsulateField))]
[JsonSerializable(typeof(EngineExtractVariable))]
[JsonSerializable(typeof(EngineInlineVariable))]
[JsonSerializable(typeof(EngineMoveToModule))]
[JsonSerializable(typeof(EngineIntroduceParameter))]
[JsonSerializable(typeof(EngineLocation))]
[JsonSerializable(typeof(EngineLocations))]
[JsonSerializable(typeof(EngineOutlineProcedure))]
[JsonSerializable(typeof(EngineOutline))]
[JsonSerializable(typeof(EngineCodeObjects))]
[JsonSerializable(typeof(EngineProjectOpened))]
[JsonSerializable(typeof(EngineReferenceLibrary[]))]
[JsonSerializable(typeof(EngineReferenceProject[]))]
[JsonSerializable(typeof(JsonElement))]
// Booleans ride the request dictionaries boxed, and a boxed value serialises only if its own
// type is registered; leaving it out fails at run time, in the middle of a keystroke.
[JsonSerializable(typeof(bool))]
[JsonSerializable(typeof(Dictionary<string, object>))]
// The live modules an import/export plan is worked out from travel as a list of these. Ahead-of-time
// serialisation needs the SHAPE named, and a nested one is not covered by naming the outer: without
// this line the call throws NoMetadataForType at run time and the planner quietly falls back, which
// is a green test against the wrong implementation (2026-08-09).
[JsonSerializable(typeof(List<Dictionary<string, object>>))]
[JsonSerializable(typeof(EngineSearchResult))]
[JsonSerializable(typeof(EngineSearchMatch))]
public sealed partial class EngineJsonContext : JsonSerializerContext;

/// <summary>
/// Converts between the editor's positions and the engine's.
///
/// The editor counts lines from one and gives no column at all for a whole line; the engine works
/// in character offsets into the module text. Converting in one place keeps the arithmetic from
/// being repeated, and repeated slightly differently, at every call site.
/// </summary>
public static class TextPositions
{
    /// <summary>
    /// Offsets at which each line begins. Built once per module version and reused, because
    /// converting a diagnostic without it costs a scan of the whole module per diagnostic.
    /// </summary>
    public static int[] LineStarts(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        var starts = new List<int>(Math.Max(16, text.Length / 40)) { 0 };

        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '\n')
            {
                starts.Add(i + 1);
            }
        }

        return [.. starts];
    }

    /// <summary>
    /// Converts a character offset to a one-based line and column, which is what both the editor
    /// and the editing surface use.
    /// </summary>
    public static (int Line, int Column) ToLineColumn(int[] lineStarts, int offset)
    {
        ArgumentNullException.ThrowIfNull(lineStarts);

        if (lineStarts.Length == 0)
        {
            return (1, 1);
        }

        var low = 0;
        var high = lineStarts.Length - 1;

        while (low < high)
        {
            var middle = (low + high + 1) / 2;

            if (lineStarts[middle] <= offset)
            {
                low = middle;
            }

            else
            {
                high = middle - 1;
            }
        }

        return (low + 1, offset - lineStarts[low] + 1);
    }

    /// <summary>Converts a one-based line and column back to a character offset.</summary>
    public static int ToOffset(int[] lineStarts, int line, int column)
    {
        ArgumentNullException.ThrowIfNull(lineStarts);

        if (lineStarts.Length == 0)
        {
            return 0;
        }

        var index = Math.Clamp(line - 1, 0, lineStarts.Length - 1);
        return lineStarts[index] + Math.Max(0, column - 1);
    }

    /// <summary>
    /// Converts a one-based line and column to a character offset without allocating a full
    /// <see cref="LineStarts"/> array, matching <see cref="ToOffset(int[], int, int)"/> semantics
    /// (does not clamp past <see cref="string.Length"/> so out-of-bounds edits remain detectable).
    /// </summary>
    public static int ToOffset(string text, int line, int column)
    {
        ArgumentNullException.ThrowIfNull(text);

        var targetLine = Math.Max(1, line);
        var lineStart = 0;
        var currentLine = 1;

        while (currentLine < targetLine && lineStart < text.Length)
        {
            var nl = text.IndexOf('\n', lineStart);

            if (nl < 0)
            {
                break;
            }

            lineStart = nl + 1;
            currentLine++;
        }

        return lineStart + Math.Max(0, column - 1);
    }

    /// <summary>
    /// Converts a one-based caret line and column to a character offset clamped to the line's
    /// content (before <c>\r\n</c>) or <see cref="string.Length"/> when past the last line.
    /// </summary>
    public static int ToClampedOffset(string text, int line, int column)
    {
        ArgumentNullException.ThrowIfNull(text);

        var targetLine = Math.Max(1, line);
        var lineStart = 0;
        var currentLine = 1;

        while (currentLine < targetLine && lineStart < text.Length)
        {
            var nl = text.IndexOf('\n', lineStart);

            if (nl < 0)
            {
                return text.Length;
            }

            lineStart = nl + 1;
            currentLine++;
        }

        var lineEnd = text.IndexOf('\n', lineStart);

        if (lineEnd < 0)
        {
            lineEnd = text.Length;
        }

        if (lineEnd > lineStart && text[lineEnd - 1] == '\r')
        {
            lineEnd--;
        }

        return Math.Min(lineStart + Math.Max(0, column - 1), lineEnd);
    }

    /// <summary>
    /// Converts a start and end (line, column) pair to character offsets in a single forward scan,
    /// avoiding a full <see cref="LineStarts"/> allocation for single-change edits. Matches
    /// <see cref="ToOffset(int[], int, int)"/> semantics without clamping to <see cref="string.Length"/>.
    /// </summary>
    public static (int Start, int End) ToRangeOffsets(
        string text,
        int startLine,
        int startColumn,
        int endLine,
        int endColumn
    )
    {
        ArgumentNullException.ThrowIfNull(text);

        var targetStart = Math.Max(1, startLine);
        var targetEnd = Math.Max(1, endLine);

        if (targetEnd < targetStart)
        {
            return (ToOffset(text, startLine, startColumn), ToOffset(text, endLine, endColumn));
        }

        var lineStart = 0;
        var currentLine = 1;
        var atLastLine = false;

        while (currentLine < targetStart && lineStart < text.Length)
        {
            var nl = text.IndexOf('\n', lineStart);

            if (nl < 0)
            {
                atLastLine = true;
                break;
            }

            lineStart = nl + 1;
            currentLine++;
        }

        var startOffset = lineStart + Math.Max(0, startColumn - 1);

        while (!atLastLine && currentLine < targetEnd && lineStart < text.Length)
        {
            var nl = text.IndexOf('\n', lineStart);

            if (nl < 0)
            {
                break;
            }

            lineStart = nl + 1;
            currentLine++;
        }

        var endOffset = lineStart + Math.Max(0, endColumn - 1);

        return (startOffset, endOffset);
    }
}
