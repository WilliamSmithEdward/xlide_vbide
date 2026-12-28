// Engine-side locale catalog loading and message formatting for `workspace/setLocale`.
//
// Shared VBA and Power Query analyzer messages live in `locales/<lang>.json` and are
// injected via `AnalysisWorkerState` (`setMessages` -> `setAnalyzerMessages`). The small
// handful of user-facing quick-fix and refusal strings synthesized directly by this
// engine sidecar resolve from `locales/ui.<lang>.json` with canonical English fallbacks.

import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';

/**
 * Supported XLIDE language codes sorted A to Z by English language name:
 * Bengali, Egyptian Arabic, English, French, German, Hausa, Hebrew, Hindi,
 * Indonesian, Italian, Japanese, Korean, Mandarin Chinese (Simplified),
 * Mandarin Chinese (Traditional), Marathi, Nigerian Pidgin, Portuguese,
 * Russian, Spanish, Standard Arabic, Swahili, Telugu, Urdu, Vietnamese.
 */
export const ENGINE_LANGUAGE_CODES = [
    'bn',
    'arz',
    'en',
    'fr',
    'de',
    'ha',
    'he',
    'hi',
    'id',
    'it',
    'ja',
    'ko',
    'zh-cn',
    'zh-tw',
    'mr',
    'pcm',
    'pt-br',
    'ru',
    'es',
    'ar',
    'sw',
    'te',
    'ur',
    'vi',
] as const;

export type EngineLanguageCode = (typeof ENGINE_LANGUAGE_CODES)[number];

/** Constant null-prototype lookup map so file stems used on disk are untainted literal constants. */
const SAFE_LOCALE_STEMS: Readonly<Record<string, EngineLanguageCode>> = (() => {
    const map = Object.create(null) as Record<string, EngineLanguageCode>;
    for (const code of ENGINE_LANGUAGE_CODES) {
        map[code] = code;
    }
    return Object.freeze(map);
})();

const PLACEHOLDER_RE = /\{([A-Za-z_][A-Za-z0-9_]*)\}/g;

const CANONICAL_ENGINE_UI_MESSAGES: Readonly<Record<string, string>> = Object.freeze(
    Object.assign(Object.create(null) as Record<string, string>, {
        'ui.commands.codeAction.addLibraryReference':
            'Add a reference to the {library} object library',
        'ui.engine.fixDryRun.refused':
            'Not offered: applying it would leave an error that is not there now ({code}: {detail})',
        'ui.engine.moduleNotHeld': 'This module is not one the engine holds.',
        'ui.engine.notWorkbookModule':
            "'{moduleName}' is not a module of this project. The engine was seeded with: {known}.",
        'ui.engine.nothingSeeded': '(nothing)',
        'ui.engine.liveAttribute.title': 'Exported Attribute line in live code pane',
        'ui.engine.liveAttribute.message':
            "VBE code panes cannot compile exported 'Attribute' lines. Remove this line (for supported class or member attributes, use '@PredeclaredId, '@DefaultMember, or '@Enumerator comments instead).",
        'ui.engine.liveAttribute.removeOne': 'Remove Attribute line',
        'ui.engine.liveAttribute.removeAll': 'Remove all {count} Attribute lines in module',
        'ui.engine.completion.lineLabel': 'Line label',
        'ui.engine.encapsulate.alreadyPrivate':
            "'{name}' is already Private, so nothing outside this module can reach it.",
        'ui.engine.encapsulate.backingExists':
            "'{moduleName}' already declares '{backing}', which is the name the private variable would take.",
        'ui.engine.encapsulate.fixedString':
            "'{name}' is a fixed-length String, which VBA does not allow as a property type.",
        'ui.engine.encapsulate.isArray':
            "'{name}' is an array, and VBA cannot pass one to a Property Let. Expose it through a method instead, or leave it as it is.",
        'ui.engine.encapsulate.isConst':
            "'{name}' is a Const, which is already read-only and cannot be assigned through a property.",
        'ui.engine.encapsulate.multilineDecl':
            "'{name}' is declared over more than one line, which this cannot rewrite safely. Put the declaration on one line first.",
        'ui.engine.encapsulate.noModuleVar':
            "'{moduleName}' declares no module-level variable called '{fieldName}'.",
        'ui.engine.encapsulate.procedureClash':
            "'{moduleName}' already declares a procedure called '{name}'.",
        'ui.engine.encapsulate.procedureClashSub':
            "'{moduleName}' already declares a Sub called '{name}'.",
        'ui.engine.encapsulate.sharedDeclaration':
            "'{name}' shares its declaration with {others}. Give it a line of its own first.",
        'ui.engine.encapsulate.sharedLine':
            "'{name}' shares its line with another statement. Put the declaration on its own line first.",
        'ui.engine.encapsulate.withEvents':
            "'{name}' is declared WithEvents, and its event handlers are bound to the variable rather than to a property. This one has to be done by hand.",
        'ui.engine.extractMethod.alreadyDeclaredInModule':
            "'{newName}' is already declared in this module.",
        'ui.engine.extractMethod.alreadyProcedure':
            "'{newName}' is already a procedure in this module.",
        'ui.engine.extractMethod.assignsReturnValue':
            "The selection assigns the return value of '{name}'. Extracting it would drop that return value.",
        'ui.engine.extractMethod.block.do': 'a Do loop',
        'ui.engine.extractMethod.block.for': 'a For loop',
        'ui.engine.extractMethod.block.generic': 'a block',
        'ui.engine.extractMethod.block.if': 'an If block',
        'ui.engine.extractMethod.block.select': 'a Select Case block',
        'ui.engine.extractMethod.block.while': 'a While loop',
        'ui.engine.extractMethod.block.with': 'a With block',
        'ui.engine.extractMethod.carriesResume':
            'The selection carries Resume, which resumes the procedure that handled the error. Extracting it would move where it resumes to.',
        'ui.engine.extractMethod.crossesBlock':
            'The selection starts inside {block} and ends outside it. Select whole blocks.',
        'ui.engine.extractMethod.crossesCaseArm':
            'The selection crosses a Case arm inside a Select Case block. Select statements inside one Case arm, or select the whole Select Case block.',
        'ui.engine.extractMethod.crossesElseOrElseIf':
            'The selection crosses an Else or ElseIf branch inside an If block. Select statements inside one branch, or select the whole If block.',
        'ui.engine.extractMethod.crossesIfBranch':
            'The selection crosses an {arm} branch inside an If block. Select statements inside one branch, or select the whole If block.',
        'ui.engine.extractMethod.exitLoop':
            'The selection leaves a loop with Exit {loop}, and the loop is outside it. Select the loop too.',
        'ui.engine.extractMethod.exitProcedure':
            'The selection leaves the procedure with Exit, which in a new procedure would only leave that one. Select code that runs to its end.',
        'ui.engine.extractMethod.fixedString':
            "'{name}' is a fixed-length String, which VBA does not allow as a parameter or Function return type.",
        'ui.engine.extractMethod.includesHeaderOrCloser':
            "Select statements inside '{name}', not its header line or its {closer}.",
        'ui.engine.extractMethod.includesHeaderOrCloserSub':
            "Select statements inside '{name}', not its Sub line or its {closer}.",
        'ui.engine.extractMethod.insideWithBlock':
            'The selection is inside a With block, so its leading dots would have no receiver once they move. Select the whole With block, or take the statements that do not use it.',
        'ui.engine.extractMethod.invalidRange': 'That is not a range of lines in this module.',
        'ui.engine.extractMethod.jumpedToFromOutside':
            "'{label}' is jumped to from outside the selection, so its label has to stay where it is.",
        'ui.engine.extractMethod.jumpsOutside':
            "The selection jumps to '{label}', which is outside it. Select the label too, or leave the jump behind.",
        'ui.engine.extractMethod.localDeclaredInsideUsedOutside':
            "'{name}' is declared inside the selection and used outside it. Move its declaration above the selection first.",
        'ui.engine.extractMethod.midLineContinuation':
            "The selection starts or ends in the middle of a line continuation ('_'). Select the entire continued statement.",
        'ui.engine.extractMethod.missingOptionExplicit':
            'This module does not declare Option Explicit, so an undeclared name is an implicit variable whose lifetime extraction would change. Add Option Explicit first.',
        'ui.engine.extractMethod.noCloser':
            "'{name}' has no closing {closer}, so there is nothing whole to extract from.",
        'ui.engine.extractMethod.noStatements': 'There are no statements in that selection.',
        'ui.engine.extractMethod.outsideOneProcedure':
            'Select statements inside one procedure. A selection that reaches outside a procedure, or across two of them, has no single caller to extract from.',
        'ui.engine.extractMethod.resetsOnError':
            'The selection resets error handling with On Error GoTo 0 without its matching On Error handler. Select the whole error-handling block.',
        'ui.engine.extractMethod.returnWithoutGoSub':
            'The selection carries Return without a matching GoSub inside it. Select the GoSub and its subroutine together.',
        'ui.engine.extractMethod.shadowsLocalOrParam':
            "'{newName}' is already a local or parameter of '{procedure}', which would shadow the extracted call.",
        'ui.engine.extractMethod.usesStaticLocal':
            'The selection uses a Static local, whose value outlives the call. Extracting it would change that, so this one has to be done by hand.',
        'ui.engine.extractVar.assignmentTarget':
            "'{selection}' is the name being assigned to, not a value. Select what is on the right of the '='.",
        'ui.engine.extractVar.elseIfOrCaseHeader':
            'Cannot extract a variable from an ElseIf or Case header, because a declaration above it would land in the wrong branch.',
        'ui.engine.extractVar.insideStatement': 'Select an expression inside a statement.',
        'ui.engine.extractVar.notWholeExpression':
            "'{selection}' is not a whole expression. Select all of one - a partial expression cannot be given a name.",
        'ui.engine.extractVar.outsideProcedure':
            'Select an expression inside a procedure. A declaration outside one has nowhere to put the variable.',
        'ui.engine.extractVar.partOfDeclaration':
            'That is part of a declaration, not an expression that can be given a name.',
        'ui.engine.extractVar.selectExpression': 'Select the expression to give a name to.',
        'ui.engine.extractVar.shadowedInExpression':
            "'{newName}' is used in the extracted expression, so declaring a local with that name would shadow it.",
        'ui.engine.extractVar.sharedStatementLine':
            'Cannot extract a variable from a statement that shares its line with a label, Else, or another statement.',
        'ui.engine.extractVar.singleLineIf':
            'Cannot extract a variable from a single-line If branch, because a declaration above it would run unconditionally.',
        'ui.engine.extractVar.unreadableExpression':
            'The analyzer could not read that as an expression.',
        'ui.engine.implement.alreadyImplemented':
            "'{moduleName}' already implements every member of {interfaces}.",
        'ui.engine.implement.doesNotImplement':
            "'{moduleName}' does not implement '{interfaceName}'. It implements {declared}.",
        'ui.engine.implement.incompatibleKind':
            "'{moduleName}' already declares '{stub}' with an incompatible procedure kind.",
        'ui.engine.implement.missingModule':
            "This project has no module called '{name}', so what it requires cannot be read. Check the name on the Implements line.",
        'ui.engine.implement.noImplements':
            "'{moduleName}' does not declare Implements, so there is no interface to implement. Add 'Implements <name>' below Option Explicit first.",
        'ui.engine.implement.noPublicMembers':
            "'{name}' declares no public members, so there is nothing to implement.",
        'ui.engine.inlineVar.assignedMultipleTimes':
            "'{name}' is assigned {count} times, so it does not stand for one value. Inlining it would have to choose which.",
        'ui.engine.inlineVar.bypassedByGoTo':
            "'{name}' can be bypassed by GoTo '{label}', so it cannot be inlined safely.",
        'ui.engine.inlineVar.callableSideEffects':
            "'{value}' resolves to a Function or Property Get call, so inlining it could repeat side effects or change evaluation count.",
        'ui.engine.inlineVar.conditionalOrLoop':
            "'{name}' is assigned inside a conditional or loop block that does not enclose all of its reads.",
        'ui.engine.inlineVar.impureRuntimeCall':
            "'{value}' is a function call whose value can change or have side effects across reads, so it cannot be inlined.",
        'ui.engine.inlineVar.isConst':
            "'{name}' is a Const, which is already a name for a value. Removing it is an edit, not a refactoring.",
        'ui.engine.inlineVar.isParameter':
            "'{name}' is a parameter, whose value comes from the caller. Inlining it would mean deciding what every caller passes.",
        'ui.engine.inlineVar.isStatic':
            "'{name}' is Static, so its value persists across calls and cannot be inlined.",
        'ui.engine.inlineVar.modifiedBeforeRead':
            "'{value}' is modified before '{name}' finishes being read, so inlining it would change the value.",
        'ui.engine.inlineVar.multilineDecl':
            "'{name}' is declared over more than one line, which this cannot rewrite safely.",
        'ui.engine.inlineVar.negativePowerPrecedence':
            "'{name}' is negative and raised to a power ('^'), where inlining '{value}' would change operator precedence.",
        'ui.engine.inlineVar.neverAssigned':
            "'{name}' is never assigned, so there is nothing to inline in its place.",
        'ui.engine.inlineVar.neverRead':
            "'{name}' is assigned and never read, so inlining it would leave nothing behind. Remove it instead.",
        'ui.engine.inlineVar.noName': 'There is no name here to inline.',
        'ui.engine.inlineVar.nonAtomicValue':
            "'{name}' stands for '{value}', which is not a literal or a plain name. Inlining it would need brackets, and in VBA brackets around an argument pass it by value instead of by reference - so this one has to be done by hand.",
        'ui.engine.inlineVar.notLocalInProc':
            "'{name}' is not a local declared in '{procedure}'. Only a local can be inlined.",
        'ui.engine.inlineVar.passedByRef':
            "'{name}' is passed ByRef to '{callee}', so inlining it could change what gets modified.",
        'ui.engine.inlineVar.readBeforeAssign':
            "'{name}' is read before it is assigned, so its value is not the same everywhere it appears.",
        'ui.engine.inlineVar.rhsPassedByRef':
            "'{value}' is passed ByRef to '{callee}' before '{name}' finishes being read, so inlining it could change the value.",
        'ui.engine.inlineVar.selfReference':
            "'{name}' references itself in its own assignment, so it cannot be inlined.",
        'ui.engine.inlineVar.sharedDeclLine':
            "'{name}' shares its declaration line with another statement. Put it on its own line first.",
        'ui.engine.inlineVar.singleLineIf':
            "'{name}' is assigned inside a single-line If branch, so it cannot be inlined safely.",
        'ui.engine.inlineVar.typeSuffixRead':
            "'{name}' is read with a type suffix ('{suffix}'), so inlining '{value}' would produce invalid syntax.",
        'ui.engine.introduceParameter.alreadyParameter':
            "'{name}' is already a parameter of '{procedure}'.",
        'ui.engine.introduceParameter.assignedInControlFlow':
            "'{name}' is assigned inside a conditional or loop block, so hoisting its value to callers would change when it runs.",
        'ui.engine.introduceParameter.assignedMultipleTimes':
            "'{name}' is assigned {count} times, so it does not hold one value the caller could supply.",
        'ui.engine.introduceParameter.boundSignature':
            "'{procedure}' is bound by its name to '{prefix}' (an event handler or interface member), so its signature is not this project's to change.",
        'ui.engine.introduceParameter.cannotReadCaller':
            "Could not read caller module '{module}', so call sites cannot be updated safely.",
        'ui.engine.introduceParameter.dependsOnWith':
            "'{name}' is assigned from '{value}', which depends on an enclosing With block and is not valid at call sites.",
        'ui.engine.introduceParameter.fixedLengthString':
            "'{name}' is a fixed-length String, which VBA does not allow as a parameter type.",
        'ui.engine.introduceParameter.isArray':
            "'{name}' is an array; add an array parameter by hand so ByRef semantics stay explicit.",
        'ui.engine.introduceParameter.isConst':
            "'{name}' is a Const, whose value is fixed at compile time. A parameter is not.",
        'ui.engine.introduceParameter.isStatic':
            "'{name}' is Static, so its value persists across calls and cannot become a parameter.",
        'ui.engine.introduceParameter.memberAccess':
            "'{name}' is a member access, not a local variable.",
        'ui.engine.introduceParameter.multilineHeader':
            "'{procedure}' declares its parameters over more than one line. Put the header on one line first.",
        'ui.engine.introduceParameter.neverAssigned':
            "'{name}' is never assigned, so there is no value for a caller to pass.",
        'ui.engine.introduceParameter.noName': 'There is no name here to make a parameter.',
        'ui.engine.introduceParameter.noParameterList':
            "'{procedure}' has no parameter list this can add to.",
        'ui.engine.introduceParameter.notDeclaredLocal':
            "'{name}' is not a local declared in '{procedure}'. Only a local can become a parameter.",
        'ui.engine.introduceParameter.notInProcedure':
            'Put the caret on a local variable inside a procedure.',
        'ui.engine.introduceParameter.notLocalRef':
            "'{name}' here does not refer to the local variable '{local}'.",
        'ui.engine.introduceParameter.optionalOrParamArray':
            "'{procedure}' has Optional or ParamArray parameters, so a required parameter cannot be added at the end.",
        'ui.engine.introduceParameter.propertyLetOrSet':
            "'{procedure}' is a {kind}, whose last parameter is the assigned value.",
        'ui.engine.introduceParameter.readBeforeAssignment':
            "'{name}' is read before or during its assignment, so supplying it from the caller would change its value.",
        'ui.engine.introduceParameter.recursiveAssignment':
            "'{name}' is assigned using a recursive call to '{procedure}', which cannot be rewritten in place.",
        'ui.engine.introduceParameter.sharedDeclaration':
            "'{name}' shares its declaration with other names. Give it a line of its own first.",
        'ui.engine.introduceParameter.sharedDeclarationLine':
            "'{name}' shares its declaration line with other code or spans multiple lines. Put it on its own line first.",
        'ui.engine.introduceParameter.strandedNames':
            "'{name}' is assigned from '{value}', which uses {names} - not visible where the callers are. A parameter's value has to be one a caller can write.",
        'ui.engine.introduceParameter.unreachableMembers':
            "'{name}' is assigned from '{value}', which uses {names} on '{module}' - not visible at external call sites.",
        'ui.engine.introduceParameter.unsupportedCallSite':
            "Call site at '{module}' line {line} uses named arguments, line continuation, or syntax this cannot rewrite safely.",
        'ui.engine.introduceParameter.usesMe':
            "'{name}' is assigned from '{value}', which uses 'Me' and is not valid at call sites.",
        'ui.engine.moveToModule.alreadyInModule': "'{name}' is already in '{moduleName}'.",
        'ui.engine.moveToModule.andMore': ', and {count} more',
        'ui.engine.moveToModule.anotherModule': 'another module',
        'ui.engine.moveToModule.anyOtherModule': 'any other module',
        'ui.engine.moveToModule.caretOutsideProcedure':
            'Put the caret inside the procedure to move.',
        'ui.engine.moveToModule.defTypeConflict':
            "'{sourceName}' and '{targetName}' declare different DefType rules, which changes implicit variable and parameter types.",
        'ui.engine.moveToModule.eventHandler':
            "'{name}' reads as an event handler for '{owner}', and a handler is bound to the thing that raises it.",
        'ui.engine.moveToModule.noClosingEnd':
            "'{name}' has no closing End, so there is nothing whole to move.",
        'ui.engine.moveToModule.noOtherStandardModule':
            "There is no other standard module in this project for '{name}' to move into.",
        'ui.engine.moveToModule.notStandardModule':
            "'{moduleName}' is not a standard module, and a procedure in a class, form or document belongs to it. Only a standard module's procedures can move.",
        'ui.engine.moveToModule.optionBaseConflict':
            "'{sourceName}' uses Option Base {srcBase} while '{targetName}' uses Option Base {dstBase}, which changes array bounds.",
        'ui.engine.moveToModule.optionCompareConflict':
            "'{sourceName}' uses Option Compare {srcCompare} while '{targetName}' uses Option Compare {dstCompare}, which changes string comparisons.",
        'ui.engine.moveToModule.optionExplicitConflict':
            "'{sourceName}' does not declare Option Explicit while '{targetName}' does, so moving a procedure there may introduce undeclared variable errors.",
        'ui.engine.moveToModule.optionPrivateModule':
            'One of these modules declares Option Private Module, which changes what its Public members can reach from outside. This one has to be done by hand.',
        'ui.engine.moveToModule.privateWithCallers':
            "'{name}' is Private to '{moduleName}' and is called elsewhere in '{moduleName}', so moving it to {elsewhere} would break those callers.",
        'ui.engine.moveToModule.siblingPropertyAccessors':
            "'{name}' has sibling Property accessors in '{moduleName}'. Move all accessors together by hand so the property is not split across modules.",
        'ui.engine.moveToModule.targetHasDeclaration': "'{targetName}' already declares '{name}'.",
        'ui.engine.moveToModule.targetHasProcedure':
            "'{targetName}' already declares a procedure called '{name}'.",
        'ui.engine.moveToModule.targetMissing': "This project has no module called '{targetName}'.",
        'ui.engine.moveToModule.targetNotStandard':
            "'{targetName}' is not a standard module, so a procedure moved into it would become one of its members.",
        'ui.engine.moveToModule.targetPrivateShadows':
            "'{targetName}' declares Private {names}, which would shadow what '{name}' references.",
        'ui.engine.moveToModule.targetPublicShadows':
            "'{targetName}' declares Public {names}, which would shadow what '{name}' references.",
        'ui.engine.moveToModule.usesPrivateMany':
            "'{name}' uses {names}, which are Private to '{moduleName}' and would not be reachable from {elsewhere}.",
        'ui.engine.moveToModule.usesPrivateOne':
            "'{name}' uses {names}, which is Private to '{moduleName}' and would not be reachable from {elsewhere}.",
        'ui.engine.refactor.alreadyDeclaredHere': "'{newName}' is already declared here.",
        'ui.engine.refactor.candidateMissing':
            'The {kind} candidate is missing what it needs, so it is not offered.',
        'ui.engine.refactor.caretOnLocal': 'Put the caret on a local variable inside a procedure.',
        'ui.engine.refactor.checkFailed': 'The {kind} check failed ({why}), so it is not offered.',
        'ui.engine.refactor.invalidVbaName':
            "'{newName}' is not a VBA name. A name starts with a letter and holds letters, digits and underscores.",
        'ui.engine.refactor.isVbaKeyword': "'{newName}' is a VBA keyword.",
        'ui.engine.refactor.memberAccessNotLocal':
            "'{name}' is a member access, not a local variable.",
        'ui.engine.refactor.notReferringToLocal':
            "'{name}' here does not refer to the local variable '{declared}'.",
        'ui.engine.refactor.sharedDeclarationWithOthers':
            "'{name}' shares its declaration with other names. Give it a line of its own first.",
        'ui.engine.refactor.unknownKind': "'{kind}' is not a refactoring this engine knows.",
        'ui.engine.refactor.workbookHasModule':
            "This project already has a module called '{newName}'.",
        'ui.engine.rename.alreadyDeclaredInOther':
            "'{newName}' is already declared in '{where}' and would be reached from here.",
        'ui.engine.rename.alreadyFieldOf': "'{newName}' is already a field of '{typeName}'.",
        'ui.engine.rename.alreadyNamed': 'That is already its name.',
        'ui.engine.rename.alreadyTypeHere': "'{newName}' is already declared as a type here.",
        'ui.engine.rename.alreadyTypeInOther':
            "'{newName}' is already declared as a type in '{where}'.",
        'ui.engine.rename.ambiguousMultipleModules':
            "'{modules}' each declare this name, so nothing can tell which was meant. Rename it from the declaration you mean.",
        'ui.engine.rename.ambiguousSingleModule':
            'This name is declared more than once, so nothing can tell which one was meant.',
        'ui.engine.rename.couldNotReadModule':
            "'{module}' could not be read, so nothing was renamed.",
        'ui.engine.rename.couldNotResolve':
            "'{name}' could not be resolved, so nothing was renamed.",
        'ui.engine.rename.lineLabelsUnsupported': 'Renaming line labels is not supported.',
        'ui.engine.rename.moduleChanged':
            "'{module}' changed while renaming, so nothing was renamed.",
        'ui.engine.rename.noSymbol': 'There is no symbol here to rename.',
        'ui.engine.rename.notWorkbookModule': "'{oldName}' is not a module of this project.",
        'ui.engine.rename.shadowsModuleCalls':
            "'{module}' can see a procedure called '{newName}', which would shadow the module and break every '{newName}.' call in it.",
        'ui.engine.rhs.containsColonStatement':
            "The line assigning '{declared}' contains another statement after ':', so it cannot be removed safely.",
        'ui.engine.rhs.emptyAssign': "'{declared}' is assigned nothing this can read.",
        'ui.engine.rhs.lineDoesMoreThanAssign':
            "The line assigning '{declared}' does more than assign it, so what it stands for cannot be read from it.",
        'ui.engine.rhs.multilineAssign':
            "'{declared}' is assigned over more than one line. Put the value on one line first.",
        'ui.engine.rhs.notAssignedWithEquals':
            "'{declared}' is not assigned with '=' on its own line, which is the only shape this can read.",
        'ui.engine.sync.fileWillCreateTitle': 'File: {name} (will create)',
        'ui.engine.sync.folderMismatch':
            "Folder mismatch: file is in '{diskFolder}', but @Folder declares '{annotatedFolder}'.",
        'ui.engine.sync.liveModuleNotFound': 'The live project has no module named {module}.',
        'ui.engine.sync.noneFolder': '(none)',
        'ui.engine.sync.rootFolder': '(root)',
        'ui.engine.sync.willCreate': 'Will create',
    }),
);

let activeEngineUiOverrides: Map<string, string> | null = null;
const diskCatalogCache = new Map<string, Readonly<Record<string, string>> | null>();

/** Normalizes any raw locale tag to one of the 24 supported XLIDE language codes, falling back to `en`. */
export function normalizeEngineLocale(raw: unknown): EngineLanguageCode {
    if (typeof raw !== 'string') {
        return 'en';
    }
    const cleaned = raw.trim().toLowerCase().replace(/_/g, '-');
    if (!cleaned) {
        return 'en';
    }
    if (Object.hasOwn(SAFE_LOCALE_STEMS, cleaned)) {
        return SAFE_LOCALE_STEMS[cleaned]!;
    }
    if (
        cleaned === 'zh-hans' ||
        cleaned.startsWith('zh-hans-') ||
        cleaned.startsWith('zh-cn') ||
        cleaned.startsWith('zh-sg')
    ) {
        return 'zh-cn';
    }
    if (
        cleaned === 'zh-hant' ||
        cleaned.startsWith('zh-hant-') ||
        cleaned.startsWith('zh-tw') ||
        cleaned.startsWith('zh-hk') ||
        cleaned.startsWith('zh-mo')
    ) {
        return 'zh-tw';
    }
    if (cleaned === 'ar-eg' || cleaned.startsWith('ar-eg-') || cleaned.startsWith('arz-')) {
        return 'arz';
    }
    if (cleaned === 'pt' || cleaned.startsWith('pt-')) {
        return 'pt-br';
    }
    if (cleaned === 'iw' || cleaned.startsWith('iw-')) {
        return 'he';
    }
    if (cleaned === 'in' || cleaned.startsWith('in-')) {
        return 'id';
    }
    const primary = cleaned.split('-')[0] ?? '';
    if (primary === 'zh') {
        return 'zh-cn';
    }
    if (Object.hasOwn(SAFE_LOCALE_STEMS, primary)) {
        return SAFE_LOCALE_STEMS[primary]!;
    }
    return 'en';
}

/** Sets or clears localized overrides for engine-synthesized quick-fix and refusal messages. */
export function setEngineUiMessages(catalog: Readonly<Record<string, string>> | null): void {
    if (!catalog) {
        activeEngineUiOverrides = null;
        return;
    }
    const map = new Map<string, string>();
    for (const [key, value] of Object.entries(catalog)) {
        if (typeof value === 'string' && value.length > 0) {
            map.set(key, value);
        }
    }
    activeEngineUiOverrides = map.size > 0 ? map : null;
}

/** Formats an engine-synthesized UI message with named `{placeholder}` interpolation and `en` fallback. */
export function engineUiT(
    key: string,
    params?: Readonly<Record<string, string | number | boolean | null | undefined>>,
): string {
    const template =
        activeEngineUiOverrides?.get(key) ??
        (Object.hasOwn(CANONICAL_ENGINE_UI_MESSAGES, key)
            ? CANONICAL_ENGINE_UI_MESSAGES[key]
            : undefined) ??
        key;
    if (!params) {
        return template;
    }
    return template.replace(PLACEHOLDER_RE, (whole, name: string) =>
        Object.hasOwn(params, name) && params[name] !== undefined && params[name] !== null
            ? String(params[name])
            : whole,
    );
}

function candidateLocaleDirectories(): string[] {
    const roots = new Set<string>();
    const seeds: string[] = [];
    if (typeof __dirname === 'string' && __dirname.length > 0) {
        seeds.push(__dirname);
    }
    if (typeof process.execPath === 'string' && process.execPath.length > 0) {
        seeds.push(dirname(process.execPath));
    }

    for (const seed of seeds) {
        let current = resolve(seed);
        for (let depth = 0; depth < 4; depth++) {
            roots.add(join(current, 'locales'));
            roots.add(join(current, 'ui', 'editor', 'dist', 'locales'));
            const parent = dirname(current);
            if (parent === current) {
                break;
            }
            current = parent;
        }
    }
    return [...roots];
}

/**
 * Loads `locales/<locale>.json` (`kind = 'analyzer'`) or `locales/ui.<locale>.json` (`kind = 'ui'`)
 * from the bundled installation or repository root, returning `null` for `en` or if absent.
 */
export function loadBundledLocaleCatalog(
    locale: EngineLanguageCode,
    kind: 'analyzer' | 'ui',
): Readonly<Record<string, string>> | null {
    if (locale === 'en' || !Object.hasOwn(SAFE_LOCALE_STEMS, locale)) {
        return null;
    }
    const safeStem = SAFE_LOCALE_STEMS[locale];
    if (!safeStem || safeStem === 'en') {
        return null;
    }
    const cacheKey = `${kind}:${safeStem}`;
    if (diskCatalogCache.has(cacheKey)) {
        return diskCatalogCache.get(cacheKey) ?? null;
    }

    const fileName = kind === 'ui' ? `ui.${safeStem}.json` : `${safeStem}.json`;
    for (const dir of candidateLocaleDirectories()) {
        const candidate = join(dir, fileName);
        if (!existsSync(candidate)) {
            continue;
        }
        try {
            const parsed = JSON.parse(readFileSync(candidate, 'utf8')) as unknown;
            if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
                const clean = Object.create(null) as Record<string, string>;
                for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
                    if (typeof value === 'string' && value.length > 0) {
                        clean[key] = value;
                    }
                }
                diskCatalogCache.set(cacheKey, clean);
                return clean;
            }
        } catch {
            // Try next candidate directory if unreadable or malformed.
        }
    }

    diskCatalogCache.set(cacheKey, null);
    return null;
}
