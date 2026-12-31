using System.Text.Json;
using Xlide.Vbe.Core;
using Xlide.Vbe.Shim.Diagnostics;

namespace Xlide.Vbe.Shim.Editor;

/// <summary>
/// Inbound language-intelligence, refactoring, navigation, analysis, and search messages for
/// <see cref="EditorSurface"/>.
/// </summary>
internal sealed partial class EditorSurface : IDisposable
{
    private bool TryHandleLanguageMessage(string messageType, JsonElement root)
    {
        switch (messageType)
        {
            case "completion":
                if (
                    root.GetOptionalInt32("id") is { } requestId
                    && root.GetOptionalInt32("offset") is { } offset and >= 0
                )
                {
                    CompletionRequested?.Invoke(requestId, offset, root.GetOptionalString("triggerCharacter"));
                }

                return true;

            case "immediateCompletion":
            case "immediateHover":
            case "immediateSignatureHelp":
                if (
                    root.GetOptionalInt32("id") is { } immediateRequestId
                    && root.GetOptionalString("text") is { } immediateLine
                    && root.GetOptionalInt32("offset") is { } immediateOffset
                        and >= 0 && immediateOffset <= immediateLine.Length
                )
                {
                    ImmediateQuestionAsked?.Invoke(
                        messageType switch
                        {
                            "immediateCompletion" => "completion",
                            "immediateHover" => "hover",
                            _ => "signatureHelp"
                        },
                        immediateRequestId,
                        immediateLine,
                        immediateOffset,
                        root.GetOptionalString("triggerCharacter")
                    );
                }

                return true;

            case "hover":
                if (
                    root.GetOptionalInt32("id") is { } hoverRequestId
                    && root.GetOptionalInt32("offset") is { } hoverOffset and >= 0
                )
                {
                    HoverRequested?.Invoke(hoverRequestId, hoverOffset);
                }

                return true;

            case "signatureHelp":
                if (
                    root.GetOptionalInt32("id") is { } signatureRequestId
                    && root.GetOptionalInt32("offset") is { } signatureOffset and >= 0
                )
                {
                    SignatureHelpRequested?.Invoke(signatureRequestId, signatureOffset);
                }

                return true;

            case "smartEnter":
                if (
                    root.GetOptionalInt32("id") is { } smartEnterRequestId
                    && root.GetOptionalInt32("offset") is { } smartEnterOffset and >= 0
                )
                {
                    SmartEnterRequested?.Invoke(smartEnterRequestId, smartEnterOffset);
                }

                return true;

            case "canonicalCase":
                if (
                    root.GetOptionalInt32("id") is { } caseRequestId
                    && root.GetOptionalInt32("start") is { } caseStart
                        and >= 0 && root.GetOptionalInt32("end") is { } caseEnd && caseEnd >= caseStart
                )
                {
                    var single = root.GetBooleanFlag("single");
                    var completeHeader = root.GetBooleanFlag("completeHeader");

                    // THE TEXT THE OFFSETS NAME, not whatever this shadow holds now. The
                    // offsets are the page's; the engine is handed this shadow, which the
                    // page's own changes rebuild - so a request that overtakes the change
                    // carrying them is answered against the previous text, where the same
                    // offsets sit inside other words. That is how a quick fix's
                    // `Option Explicit` came back as `Option Explicit()` with the procedure
                    // header it was inserted above eaten, on a developer's own module
                    // (xlide_vbide#25 and #27, lessons.md 83). The page is ordered to post
                    // the change first; this refuses the answer if it ever does not.
                    var shadowLength = ActiveDoc?.Text?.Length ?? -1;

                    if (root.GetOptionalInt32("fullLength") is { } caseFullLength && caseFullLength != shadowLength)
                    {
                        Log.Info(
                            $"canonicalCase: refused, the page holds {caseFullLength} character(s) where this shadow holds {shadowLength}"
                        );
                        ShowCanonicalCase(caseRequestId, []);
                        return true;
                    }

                    CanonicalCaseRequested?.Invoke(caseRequestId, caseStart, caseEnd, single, completeHeader);
                }

                return true;

            case "analysisRules":
                if (root.GetOptionalInt32("id") is { } rulesRequestId)
                {
                    AnalysisRulesRequested?.Invoke(rulesRequestId);
                }

                return true;

            case "suppressFinding":
                if (
                    root.GetNonEmptyString("module") is { } suppressModule
                    && root.GetOptionalInt32("line") is { } suppressLine
                        and >= 1 && root.GetNonEmptyString("code") is { } suppressCode
                )
                {
                    SuppressFindingRequested?.Invoke(
                        suppressModule,
                        root.GetOptionalString("project"),
                        suppressLine,
                        suppressCode
                    );
                }

                return true;

            case "setRuleSeverity":
                if (
                    root.GetNonEmptyString("code") is { } ruleCode
                    && root.GetNonEmptyString("severity") is { } ruleSeverity
                )
                {
                    RuleSeverityChangeRequested?.Invoke(ruleCode, ruleSeverity);
                }

                return true;

            case "codeAction":
                if (
                    root.GetOptionalInt32("id") is { } fixRequestId
                    && root.GetOptionalInt32("start") is { } fixStart
                        and >= 0 && root.GetOptionalInt32("end") is { } fixEnd && fixEnd >= fixStart
                )
                {
                    CodeActionsRequested?.Invoke(
                        fixRequestId,
                        fixStart,
                        fixEnd,
                        root.GetOptionalString("module"),
                        root.GetOptionalString("project")
                    );
                }

                return true;

            case "refactorings":
                if (root.GetOptionalInt32("id") is { } refactoringsRequestId)
                {
                    // Checked here, at the boundary, before anything is relayed. A request the
                    // page built wrong is answered at once with no verdicts, which the page
                    // reads as nothing vouched for, rather than left to time out.
                    if (
                        root.TryGetProperty("candidates", out var refactoringsCandidatesElement)
                        && Xlide.Vbe.Core.Engine.EngineRefactorCandidate.TryReadAll(
                            refactoringsCandidatesElement,
                            out var refactoringsCandidates
                        )
                    )
                    {
                        RefactoringsRequested?.Invoke(refactoringsRequestId, refactoringsCandidates);
                    }

                    else
                    {
                        Log.Warn("refactorings: the page asked with candidates this boundary will not relay");
                        ShowRefactorings(refactoringsRequestId, []);
                    }
                }

                return true;

            case "undoRename":
                if (root.GetOptionalInt32("id") is { } undoRequestId)
                {
                    RenameUndoRequested?.Invoke(undoRequestId);
                }

                return true;

            case "rename":
                if (
                    root.GetOptionalInt32("id") is { } renameRequestId
                    && root.GetOptionalInt32("offset") is { } renameOffset
                        and >= 0 && root.GetNonEmptyString("newName") is { } renameNewName
                )
                {
                    RenameRequested?.Invoke(renameRequestId, renameOffset, renameNewName);
                }

                return true;

            case "introduceParameter":
                if (
                    root.GetOptionalInt32("id") is { } introduceRequestId
                    && root.GetOptionalInt32("offset") is { } introduceOffset and >= 0
                )
                {
                    IntroduceParameterRequested?.Invoke(introduceRequestId, introduceOffset);
                }

                return true;

            case "moveToModule":
                if (
                    root.GetOptionalInt32("id") is { } moveRequestId
                    && root.GetOptionalInt32("offset") is { } moveOffset
                        and >= 0 && root.GetNonEmptyString("targetModule") is { } moveTarget
                )
                {
                    MoveToModuleRequested?.Invoke(moveRequestId, moveOffset, moveTarget);
                }

                return true;

            case "inlineVariable":
                if (
                    root.GetOptionalInt32("id") is { } inlineRequestId
                    && root.GetOptionalInt32("offset") is { } inlineOffset and >= 0
                )
                {
                    InlineVariableRequested?.Invoke(inlineRequestId, inlineOffset);
                }

                return true;

            case "extractVariable":
                if (
                    root.GetOptionalInt32("id") is { } variableRequestId
                    && root.GetOptionalInt32("startOffset") is { } variableStart
                        and >= 0
                            && root.GetOptionalInt32("endOffset") is { } variableEnd
                            && variableEnd > variableStart
                            && root.GetNonEmptyString("newName") is { } variableName
                )
                {
                    ExtractVariableRequested?.Invoke(variableRequestId, variableStart, variableEnd, variableName);
                }

                return true;

            case "encapsulateField":
                if (
                    root.GetOptionalInt32("id") is { } encapsulateRequestId
                    && root.GetNonEmptyString("fieldName") is { } encapsulateField
                )
                {
                    EncapsulateFieldRequested?.Invoke(encapsulateRequestId, encapsulateField);
                }

                return true;

            case "implementInterface":
                if (root.GetOptionalInt32("id") is { } implementRequestId)
                {
                    ImplementInterfaceRequested?.Invoke(implementRequestId, root.GetOptionalString("interfaceName"));
                }

                return true;

            case "extractMethod":
                if (
                    root.GetOptionalInt32("id") is { } extractRequestId
                    && root.GetOptionalInt32("startLine") is { } extractStart
                        and >= 1
                            && root.GetOptionalInt32("endLine") is { } extractEnd
                            && extractEnd >= extractStart
                            && root.GetNonEmptyString("newName") is { } extractName
                )
                {
                    ExtractMethodRequested?.Invoke(extractRequestId, extractStart, extractEnd, extractName);
                }

                return true;

            case "renameModule":
                if (
                    root.GetOptionalInt32("id") is { } modRenameRequestId
                    && root.GetNonEmptyString("module") is { } modRenameModule
                    && root.GetNonEmptyString("newName") is { } modNewName
                )
                {
                    ModuleRenameRequested?.Invoke(
                        modRenameRequestId,
                        modRenameModule,
                        root.GetOptionalString("project"),
                        modNewName
                    );
                }

                return true;

            case "definition":
            case "references":
                if (
                    root.GetOptionalInt32("id") is { } navRequestId
                    && root.GetOptionalInt32("offset") is { } navOffset and >= 0
                )
                {
                    // The declaration counts as a use unless the page says otherwise, which
                    // is what the editor's own "find all references" means by the word.
                    var includeDeclaration = root.GetOptionalBoolean("includeDeclaration") != false;
                    var excludeReturnAssignments = root.GetOptionalBoolean("excludeReturnAssignments") == true;

                    // Named by the page when it knows which module it means: a lens in
                    // the other half of a split. Unnamed, the shown module is the one asked.
                    NavigationRequested?.Invoke(
                        navRequestId,
                        navOffset,
                        messageType == "references",
                        includeDeclaration,
                        excludeReturnAssignments,
                        root.GetNonEmptyString("module"),
                        root.GetOptionalString("project")
                    );
                }

                return true;

            case "referenceCount":
                if (
                    root.GetOptionalInt32("id") is { } countRequestId
                    && root.GetNonEmptyString("module") is { } countModule
                    && root.GetOptionalInt32("offset") is { } countOffset and >= 0
                )
                {
                    ReferenceCountRequested?.Invoke(
                        countRequestId,
                        countModule,
                        root.GetOptionalString("project"),
                        countOffset
                    );
                }

                return true;

            case "loopSync":
                if (
                    root.GetOptionalInt32("id") is { } loopRequestId
                    && root.GetOptionalInt32("offset") is { } loopOffset and >= 0
                )
                {
                    LoopSyncRequested?.Invoke(loopRequestId, loopOffset);
                }

                return true;

            case "outline":
                if (
                    root.GetOptionalInt32("id") is { } outlineRequestId
                    && root.GetNonEmptyString("module") is { } outlineModule
                )
                {
                    OutlineRequested?.Invoke(outlineRequestId, outlineModule, root.GetOptionalString("project"));
                }

                return true;

            case "codeObjects":
                if (
                    root.GetOptionalInt32("id") is { } objectsRequestId
                    && root.GetNonEmptyString("module") is { } objectsModule
                )
                {
                    CodeObjectsRequested?.Invoke(
                        objectsRequestId,
                        objectsModule,
                        root.GetOptionalString("project"),
                        root.GetOptionalString("text")
                    );
                }

                return true;

            case "eventHandler":
                if (
                    root.GetNonEmptyString("module") is { } handlerModule
                    && root.GetNonEmptyString("object") is { } handlerObject
                    && root.GetNonEmptyString("event") is { } handlerEvent
                )
                {
                    EventHandlerRequested?.Invoke(
                        handlerModule,
                        root.GetOptionalString("project"),
                        handlerObject,
                        handlerEvent
                    );
                }

                return true;

            case "semanticTokens":
                if (
                    root.GetOptionalInt32("id") is { } colourRequestId
                    && root.GetNonEmptyString("module") is { } colourModule
                )
                {
                    SemanticTokensRequested?.Invoke(colourRequestId, colourModule, root.GetOptionalString("project"));
                }

                return true;

            case "search":
            case "replaceAll":
            case "replaceMatch":
                if (root.GetOptionalInt32("id") is { } searchRequestId && root.GetNonEmptyString("query") is { } query)
                {
                    var matchCase = root.GetBooleanFlag("matchCase");
                    var wholeWord = root.GetBooleanFlag("wholeWord");
                    var asPattern = root.GetBooleanFlag("regex");
                    var codeOnly = root.GetBooleanFlag("codeOnly");
                    var preserveCase = root.GetBooleanFlag("preserveCase");
                    var scope = root.GetOptionalString("scope") ?? "module";

                    if (messageType == "search")
                    {
                        SearchRequested?.Invoke(
                            searchRequestId,
                            query,
                            matchCase,
                            wholeWord,
                            asPattern,
                            codeOnly,
                            scope
                        );
                    }

                    else if (messageType == "replaceMatch")
                    {
                        if (
                            root.GetNonEmptyString("targetModule") is { } targetModule
                            && root.GetOptionalInt32("targetLine") is { } targetLine
                            && root.GetOptionalInt32("targetColumn") is { } targetColumn
                        )
                        {
                            var replacement = root.GetOptionalString("replacement") ?? string.Empty;
                            var targetProject = root.GetOptionalString("targetProject");
                            ReplaceMatchRequested?.Invoke(
                                searchRequestId,
                                query,
                                matchCase,
                                wholeWord,
                                asPattern,
                                codeOnly,
                                preserveCase,
                                scope,
                                replacement,
                                new SearchReplaceTarget(targetProject, targetModule, targetLine, targetColumn)
                            );
                        }
                    }

                    else
                    {
                        var replacement = root.GetOptionalString("replacement") ?? string.Empty;
                        var targets = ParseSearchReplaceTargets(root, "targets");
                        var excludeTargets = ParseSearchReplaceTargets(root, "excludeTargets");

                        ReplaceAllRequested?.Invoke(
                            searchRequestId,
                            query,
                            matchCase,
                            wholeWord,
                            asPattern,
                            codeOnly,
                            preserveCase,
                            scope,
                            replacement,
                            targets,
                            excludeTargets
                        );
                    }
                }

                return true;

            default:
                return false;
        }
    }

    private static SearchReplaceTarget[]? ParseSearchReplaceTargets(JsonElement root, string propertyName)
    {
        if (!root.TryGetProperty(propertyName, out var element) || element.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        var list = new List<SearchReplaceTarget>();

        foreach (var item in element.EnumerateArray())
        {
            if (
                item.ValueKind == JsonValueKind.Object
                && item.GetNonEmptyString("module") is { } mod
                && item.GetOptionalInt32("line") is { } ln
                && item.GetOptionalInt32("column") is { } col
            )
            {
                list.Add(new SearchReplaceTarget(item.GetOptionalString("project"), mod, ln, col));
            }
        }

        return [.. list];
    }
}
