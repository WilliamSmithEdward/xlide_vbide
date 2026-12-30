// Wire protocol between the add-in and this engine.
//
// JSON-RPC 2.0, one object per line. Newline framing rather than length headers because every
// message is a single line of JSON and a reader that splits on newlines cannot desynchronise on a
// miscounted byte.
//
// Positions are UTF-16 character offsets into a module's source, not line and column. That is the
// analyzer's own currency, so the conversion happens once, at the add-in boundary, where the line
// and column the editor reports are turned into an offset. Doing it here instead would mean
// carrying a line index for every module on both sides of the pipe.

/** A request from the add-in. */
export interface JsonRpcRequest {
    jsonrpc: '2.0';
    /** Absent for notifications, which are not answered. */
    id?: number | string;
    method: string;
    params?: unknown;
}

/** A response to a request that carried an id. */
export interface JsonRpcResponse {
    jsonrpc: '2.0';
    id: number | string;
    result?: unknown;
    error?: JsonRpcError;
}

export interface JsonRpcError {
    code: number;
    message: string;
    data?: unknown;
}

/** Standard JSON-RPC codes, plus the one case this engine adds. */
export const ErrorCode = {
    ParseError: -32700,
    InvalidRequest: -32600,
    MethodNotFound: -32601,
    InvalidParams: -32602,
    InternalError: -32603,
    /** The engine has no current source for the project, or a stale one. Send project/open again. */
    ProjectNotSeeded: -32000,
} as const;

/** One module as the add-in reads it out of the editor. */
export interface ModulePayload {
    moduleName: string;
    source: string;
    /** Host component type: standard, class, document, or userform. */
    type?: string;
    /** For document modules, which document kind, so event handlers resolve. */
    documentType?: string;
    /**
     * For userform modules, the controls: members the text never declares, read off the
     * designer by the host. Name plus the type completion resolves it as - MSForms.ComboBox
     * and friends - which is the shape the analyzer's implicitMembers option takes
     * (xlide_vscode#17). The host supplies them because a CodeModule's text carries no .frm
     * header for the analyzer to parse them from.
     */
    implicitMembers?: { name: string; type: string; eventClass?: string }[];
    /**
     * The class a design makes the module, which is what `Me` is there: `Access.Form` or
     * `Access.Report` behind an Access form or report (#240). No host sends it. The engine reads
     * it, the module's type and its members out of the database named by the project's
     * `filePath`, because the VBE says nothing about a form that is not a component
     * (accessDesigns.ts).
     */
    designerClass?: string;
    /**
     * `Attribute VB_PredeclaredId = True`, which gives a class module a default instance and so
     * makes its own name usable as a value: `Ticket.ChangeTest` is legal against a predeclared
     * class and `Variable not defined` against a plain one (xlide_vscode#47).
     *
     * THREE STATES, and absent is not false. The attribute is invisible in the code pane, so a
     * host that has not read the export header must send NOTHING rather than guess: a wrong
     * `false` puts a red squiggle on every use of a legitimately predeclared singleton, and the
     * stdVBA library alone is a dozen of them. Only a vouched-for `false` reports.
     */
    predeclaredId?: boolean;
    /**
     * `Attribute VB_Exposed`, which decides whether ANOTHER project that references this one
     * can name the class (#207). Read from the saved file like the flag above, and three
     * states for the same reason: absent is "the host cannot vouch for it", and a class is
     * hidden from a referencing project only on a vouched-for `false`.
     */
    exposed?: boolean;
    /**
     * Member-level `Attribute <Member>.VB_UserMemId = <id>` entries (e.g. `0` for default member,
     * `-4` for `For Each` enumerator) extracted from the saved project or live annotations (#497).
     */
    userMemIds?: readonly { member: string; id: number }[];
}

/**
 * One reference that is another VBA project rather than a type library: an .xlam, a Word
 * template. `name` is what the reference calls the project. `projectId` is that project's id
 * in this session when it is one of the open ones, which is what lets the engine read what
 * it offers; absent when the host could not tell which open project it is.
 */
export interface ReferenceProjectPayload {
    name: string;
    projectId?: string;
}

/** project/open: replaces everything the engine knows about a project. */
export interface ProjectOpenParams {
    projectId: string;
    /**
     * Increases whenever the module set or any module's text changes. The engine refuses analysis
     * carrying a generation it has not been seeded with, rather than answering from stale sources.
     */
    generation: number;
    modules: ModulePayload[];
    /**
     * The file the project was opened from, where the host is Access. A form or a report there
     * is an object in the database rather than a component of the project, so its class and its
     * controls are read from this file (#240). Absent from every other host, and from a database
     * that has no file yet; absent means the designs are unknown, never that there are none.
     */
    filePath?: string;
    /**
     * Which Office application the add-in is loaded into: `excel`, `word`, `powerpoint`,
     * `access`, `outlook`, `visio`, `project`, or `other`.
     *
     * The VBE is shared and this product runs in all of them. Absent is treated as `excel`, which
     * is what every caller before 2026-08-18 meant and keeps an older shim working against a
     * newer engine.
     */
    host?: string;
    /**
     * The project's own conditional compilation arguments, raw as the VBE property holds them
     * (`Name = Value : Name = Value`), read by the add-in out of the saved package.
     *
     * Raw rather than parsed, because `parseProjectConditionalConstants` is the one implementation
     * of that format and a second would eventually disagree with it about what `-1` means. Absent
     * from a project that declares none, and from a host that has not read them - which is not the
     * same as a project whose flags are all undefined, though it analyses the same way.
     */
    conditionalConstants?: string;

    /**
     * The type library GUIDs this project references, as the references themselves declare them.
     *
     * A project that references another application's library can name its types: an Excel
     * workbook referencing Word compiles `Dim wd As Word.Application`, and those members are
     * checked against Word's model rather than reported as unknown. From the analyzer's 10.0.0
     * the absence of this is not neutral - it reports `missing-library-reference`, a compile
     * error, on exactly that code.
     *
     * GUIDs, because the GUID is a library's identity and its name is only what it calls itself.
     * They are mapped to hosts by the analyzer's own table, so this engine holds no list of its
     * own to fall behind, and a library the analyzer has no model for maps to nothing and is
     * the host's type-library snapshot is used when no built-in model exists.
     */
    referenceGuids?: readonly string[];
    /** Non-Office referenced type libraries read from this machine's registered type metadata. */
    referenceLibraries?: readonly ReferenceLibraryPayload[];
    /**
     * The NAME of every library the project references, broken ones included, as each reference
     * calls itself (`VBA`, `Excel`, `stdole`, `ADODB`), and the project's own name (`VBAProject`).
     *
     * The analyzer reads these to judge a type qualified by a library: `Dim c As ADODB.Connection`
     * in a project without ActiveX Data Objects is the VBE's "User-defined type not defined"
     * (xlide_vscode#1477). The GUIDs above cannot answer that, because most libraries are not
     * modelled. THREE STATES: absent means the references could not all be read, and the rules
     * that read them stay silent; an incomplete list sent as complete would report code that
     * compiles. Both are sent together or not at all.
     */
    referenceNames?: readonly string[];
    projectName?: string;
    /**
     * Which of the references are other VBA projects (#207). Their Public names are usable
     * here and are in no type library, so the analyzer is told what each offers, built from
     * that project's own seed. Sent with `referenceNames` or not at all.
     */
    referenceProjects?: readonly ReferenceProjectPayload[];
}

export interface ReferenceLibraryPayload {
    name: string;
    guid: string;
    types: readonly {
        name: string;
        kind: string;
        members: readonly { name: string; kind: string; signature: string }[];
    }[];
}

/** textDocument/diagnostics: analyse one module. */
export interface DiagnosticsParams {
    /** Stable key for the module being edited, used to hold incremental state. */
    documentKey: string;
    projectId?: string;
    generation?: number;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    moduleName: string;
    moduleType?: string;
    documentType?: string;
    /**
     * Optional live designer members for THIS analysis, overriding the seeded copy at the
     * worker - for a host that wants findings against the designer as it stands right now
     * rather than as it stood at the last reseed. Omitted, the seeded members answer.
     */
    implicitMembers?: { name: string; type: string }[];
    /** Per-rule severity overrides keyed by diagnostic code. */
    severityOverrides?: Record<string, string>;
    /**
     * The caret, when the module is the one being typed in. The analyzer holds back the
     * transient complaints of an expression mid-edit at this position, so typing does not
     * squiggle against itself.
     */
    activeIncompleteExpressionOffset?: number;
}

/** A single finding. Spans are UTF-16 offsets into the analysed source. */
export interface DiagnosticPayload {
    code?: string;
    message: string;
    severity: string;
    span: { start: number; end: number };

    /**
     * The same span as one-based lines and columns, measured against THE TEXT THIS ENGINE
     * ANALYSED.
     *
     * An offset means nothing without the text it was counted in, and the caller does not know
     * which text that was: a request may carry its own source, or leave the engine to choose
     * between the live copy and the seeded one. The caller used to convert with whatever text it
     * happened to hold, and when the two differed every finding in the module landed somewhere
     * else. Formatting a module was the reliable way to see it, because it moves every character
     * after the indent: a finding at 6:11 came back at 6:6 and stayed there, pointing six columns
     * left of the word it was about.
     *
     * Converting here is the only place that cannot be wrong, because this is where the text is.
     */
    at: DiagnosticPosition;

    /**
     * How the finding should be PRESENTED, where that is not the severity's business.
     *
     * `unnecessary` is code the module does not need - the dead-code rules - and an editor
     * fades it rather than underlining it, which is the whole difference between "here are forty
     * three things you got wrong" and "these forty three lines are doing nothing". The analyzer
     * carries it per rule in its own metadata; it is attached per FINDING here so a caller needs
     * nothing but the finding to draw it correctly, and cannot draw it wrongly by asking for the
     * catalog too late.
     */
    tag?: 'unnecessary';
}

/** A span in one-based lines and columns, which is what an editor draws with. */
export interface DiagnosticPosition {
    startLine: number;
    startColumn: number;
    endLine: number;
    endColumn: number;
}

export interface DiagnosticsResult {
    diagnostics: DiagnosticPayload[];
    /** Whether the analyser reused per-procedure work or ran a full pass. */
    mode?: 'full' | 'incremental';
    /** For a request naming no source: whether the engine holds a live copy of the module. */
    liveHeld?: boolean;
}

/**
 * textDocument/completion: what can be typed at an offset.
 *
 * The source travels with the request because the developer is mid-keystroke: the engine's seeded
 * copy of this module is as old as the last write-back, and completions against that would offer
 * members of a receiver that no longer exists on the line. The other modules' seeded sources are
 * current enough for the project facts they contribute.
 */
export interface CompletionParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset of the caret into that source. */
    offset: number;
    /** Character that auto-triggered completion (for example ".", ",", "(", "=", " ", "+"). */
    triggerCharacter?: string;
    moduleType?: string;
    documentType?: string;
}

/** One completion. The kind is the analyzer's own vocabulary; the surface maps it to icons. */
export interface CompletionItemPayload {
    label: string;
    kind: string;
    detail?: string;
    documentation?: string;
    /** May contain editor snippet placeholders; the surface inserts it as a snippet when it does. */
    insertText?: string;
    filterText?: string;
    sortText?: string;
}

export interface CompletionResult {
    items: CompletionItemPayload[];
}

/**
 * textDocument/hover: describe the identifier at an offset. The source travels with the request
 * for the same liveness reason completion's does.
 */
export interface HoverParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset into that source. */
    offset: number;
    moduleType?: string;
    documentType?: string;
}

/** A resolved hover. The span is UTF-16 offsets into the request's source. */
export interface HoverPayload {
    /** Declaration line, rendered as VBA code. */
    signature: string;
    /** Plain-text facts: origin module, visibility, source note. */
    details: string[];
    /** Markdown documentation when any is known. */
    documentation?: string;
    span: { start: number; end: number };
}

export interface HoverResult {
    hover: HoverPayload | null;
}

/**
 * textDocument/signatureHelp: the call tip for the argument list the caret is inside. Same
 * liveness rule as completion.
 */
export interface SignatureHelpParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset into that source. */
    offset: number;
    moduleType?: string;
    documentType?: string;
}

/** One parameter slot, its label exactly as it appears in the signature line. */
export interface SignatureParameterPayload {
    label: string;
    documentation?: string;
}

/** A resolved call tip: the signature line and which parameter is active. */
export interface SignatureInfoPayload {
    label: string;
    parameters: SignatureParameterPayload[];
    activeParameter: number;
    documentation?: string;
    details?: string[];
}

export interface SignatureHelpResult {
    signature: SignatureInfoPayload | null;
}

/** A text replacement, offsets into the request's source. An insertion has start === end. */
export interface TextEditPayload {
    start: number;
    end: number;
    text: string;
}

/**
 * textDocument/smartEnter: what Enter should leave behind. The source is the text just after
 * the newline went in; the offset names where it went in, which is the end of the line Enter
 * was pressed on. Same liveness rule as completion.
 */
/**
 * debug/liveSource: what the engine is holding for a module.
 *
 * Every finding is computed against that copy, and it is maintained incrementally rather than
 * re-sent whole, so a squiggle on the wrong line is always the same question: does this match
 * the surface? Debug-only in spirit; harmless in any build.
 */
export interface LiveSourceParams {
    projectId: string;
    moduleName: string;
    /** The text itself, rather than only its shape. Large, so asked for deliberately. */
    includeText?: boolean;
}

export interface LiveSourceResult {
    /** False when the engine has no live copy at all, which is different from an empty one. */
    held: boolean;
    lines: number;
    source: string | null;
}

export interface SmartEnterParams {
    projectId: string;
    moduleName: string;
    /** The module text just after the newline, when sent; the live copy otherwise. */
    source?: string;
    /** UTF-16 offset at which the newline was inserted. */
    offset: number;
    moduleType?: string;
    documentType?: string;

    /*
     * The developer's typing settings, sent per call.
     *
     * They used to be constants in onType.ts with a comment saying the surface had no settings
     * page yet. It has had one for some time: the dialog offered a block layout and two comment
     * options, the page persisted them, the shim stored them and the api reported them, and
     * nothing ever reached the code that acts on them. Three inert switches (2026-08-08).
     */

    /** Spacer lines around the body, or the body against the closer. */
    blockLayout?: 'comfy' | 'compact';
    /** Enter at the end of a whole-line comment continues the apostrophes. */
    continueCommentOnNewline?: boolean;
    /** A continued comment also mirrors the spaces after the apostrophes. */
    mirrorCommentSpacing?: boolean;
    /** One indent level, as the editor writes it: a tab, or a run of spaces. */
    indentUnit?: string;
}

export interface SmartEnterResult {
    edits: TextEditPayload[];
    /** Where the caret belongs in the text as it stands after the edits; null with no edits. */
    caret: number | null;
}

/**
 * textDocument/canonicalCase: the case corrections for a span. The single form corrects only
 * the identifier ending at the span's end. completeHeader also finishes a bare procedure
 * header's parentheses, and is only meaningful when the span is a whole line.
 */
export interface CanonicalCaseParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    start: number;
    end: number;
    single?: boolean;
    completeHeader?: boolean;
    moduleType?: string;
    documentType?: string;
}

export interface CanonicalCaseResult {
    edits: TextEditPayload[];
}

/**
 * textDocument/loopSync: when the edit at an offset touched a simple For/For Each iterator or
 * its Next name, the paired rename for the other side.
 */
export interface LoopSyncParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset just after the edit. */
    offset: number;
    moduleType?: string;
    documentType?: string;
}

export interface LoopSyncResult {
    edits: TextEditPayload[];
}

/**
 * textDocument/codeAction: the quick fixes offered over a span.
 *
 * A span rather than an offset, because the surface asks about a selection as readily as a caret,
 * and an empty selection is a span whose ends meet. No diagnostics travel with the request: the
 * engine resolves fixes from the analysis it holds, which carries the fix data the surface never
 * saw. Same liveness rule as completion - the source of the module being typed in travels with
 * the request, since a fix must edit the text on screen and not the text last written back.
 */
/**
 * analysis/rules: the analyzer's whole rule catalog, with each rule's LEGAL severity moves.
 *
 * The guard is upstream's, not ours: a warning or information rule may be turned 'off'; a rule
 * whose default is 'error' may at most be downgraded to 'warning', and only where the analyzer
 * marks that safe - most error rules mirror a VBE compile failure and allow nothing. The modal
 * and the api both render from this, so neither can offer a move the analyzer would ignore.
 */
export interface AnalysisRulePayload {
    code: string;
    title: string;
    category: string;
    defaultSeverity: string;
    /** The override values this rule accepts; empty means the rule cannot be changed. */
    allowed: string[];
    /**
     * Where a suppression comment can aim for this rule, in the analyzer's own vocabulary
     * ('line', 'module', ...). A module-scoped finding anchors at (1,1) and no next-line
     * directive can cover it - the file directive is the one that works, and a writer that
     * does not know the scope writes comments that suppress nothing.
     */
    suppressionScopes: string[];
}

export interface AnalysisRulesResult {
    rules: AnalysisRulePayload[];
}

export interface CodeActionParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offsets into that source. An empty selection has start === end. */
    start: number;
    end: number;
    moduleType?: string;
    documentType?: string;
    /**
     * Where `"Declare '<var>' As <Type> in this procedure"` quick fixes insert `Dim`:
     * `'top'` (default, below existing declarations) or `'aboveUsage'` (directly above
     * the first usage of the variable in the procedure) (#540).
     */
    declareVariablePosition?: 'top' | 'aboveUsage';
}

/** One quick fix: what to call it, the finding it answers, and the edits that apply it. */
export interface CodeActionPayload {
    title: string;
    /** Whether the editor should offer this one first. */
    isPreferred?: boolean;
    /** The diagnostic code it answers, so the surface can attach it to the right squiggle. */
    code?: string;
    /** The finding's own span, for the same reason. */
    span: { start: number; end: number };
    edits: TextEditPayload[];

    /**
     * A fix the HOST carries out, instead of edits the surface applies.
     *
     * Some fixes are not text. Adding a type library reference writes a record into the project,
     * which no edit to a module can do, so the action names what the host should do and the
     * surface posts it back rather than editing anything. `edits` is empty for such an action.
     *
     * The add-in already had this channel for applying a module's annotations to its attributes;
     * the engine could not use it because its own action shape stopped at edits.
     */
    command?: string;

    /** The command's arguments, in the order the host's handler reads them. */
    arguments?: readonly string[];

    /**
     * Why this fix is WITHHELD, when it is: it was applied to a copy of the text, the copy was
     * analysed, and it would leave an error the module does not have now (#187). The action
     * still travels, so the surface can say what was not offered and why instead of showing a
     * lightbulb with an entry missing and no account of it. Absent on a fix that may be offered.
     */
    refused?: string;
}

export interface CodeActionResult {
    actions: CodeActionPayload[];
}

/**
 * textDocument/definition and textDocument/references: where the identifier at an offset is
 * declared, and everywhere else it is used.
 *
 * Both are answered within one workbook and never across two. Two open workbooks can each hold a
 * Module1 and a Recalculate, and they are unrelated. Same liveness rule as completion for the
 * module being typed in; the other modules answer from the live text the engine holds for them,
 * because the answer is a line the surface will scroll to and the surface shows live text.
 */
export interface NavigationParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset into that source. */
    offset: number;
    moduleType?: string;
    documentType?: string;
    /** references only: whether the declaration itself is one of the answers. */
    includeDeclaration?: boolean;
    /**
     * references only: when true and the target offset is on a Function or Property Get header,
     * exclude return-value slot writes (`FuncName = ...`, `Set FuncName = ...`) inside that
     * procedure's own body. CodeLens uses this so every function is not counted as self-referenced
     * while recursive reads, Find All References (Shift+F12), and Rename stay untouched (#614).
     */
    excludeReturnAssignments?: boolean;
}

/** One place in the workbook: which module, and a 1-based line and column into its live text. */
export interface LocationPayload {
    module: string;
    line: number;
    column: number;
    length: number;
    /**
     * What the occurrence DOES - 'read' | 'write' | 'readwrite' - classified upstream from the
     * statement it sits in (xlide_vscode#55). Absent on paths that do not classify: a type
     * name's occurrences, and a definition answer. The gray zone is deliberate upstream: a
     * variable passed where a ByRef parameter might write it stays a read, because the write
     * claim needs call-site resolution and is wrong for every ByVal.
     */
    kind?: string;
    /**
     * The line the reference sits on, trimmed for a results list.
     *
     * Carried because the surface's own references list renders TEXT rather than editor models,
     * and only modules with a tab open have a model. Sending the line is what lets a reference in
     * a module nobody has opened be shown at all - which is the reference most worth showing.
     */
    preview?: string;
}

export interface NavigationResult {
    locations: LocationPayload[];
}

/**
 * textDocument/rename: the new text of every module a rename changes, across the workbook and
 * never past it.
 *
 * Whole module texts rather than edits, because the add-in writes modules and a module with no
 * tab open has no editor to apply an edit list to. The engine holds every module's current text
 * anyway, so producing the result of the edit is free and leaves nothing for two sides to
 * disagree about.
 */
export interface RenameParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset of the symbol being renamed. */
    offset: number;
    newName: string;
    moduleType?: string;
    documentType?: string;
}

/** One module a rename rewrites: its name, and what it says afterwards. */
export interface RenamedModulePayload {
    module: string;
    source: string;
    /** How many occurrences were replaced in it, for the summary the surface shows. */
    replaced: number;
}

export interface RenameResult {
    modules: RenamedModulePayload[];
    /** The name as it stood, so the surface can say what it renamed. */
    oldName?: string;
    /** Present when nothing was renamed, saying why in words a developer can act on. */
    refused?: string;
    /**
     * Present when what was renamed is a MODULE rather than a symbol inside one. Its name lives
     * on the component rather than in any module's text, so the add-in has that half to do; the
     * texts here are what the rest of the workbook must say once it has.
     */
    module?: string;
    /**
     * Uses of the old name the rename deliberately did not touch, because another module declares
     * the same name and nothing can prove which one a bare call meant. Reported rather than
     * silently skipped: the developer is the only one who knows, and they cannot decide about a
     * call nobody told them about.
     */
    ambiguous?: LocationPayload[];
}

/**
 * textDocument/extractMethod: whole selected statements lifted into a Private procedure below the
 * one they came from, with the selection replaced by the call.
 *
 * Lines rather than offsets, because extraction is a statement operation: half a statement cannot
 * become a procedure, and a surface that sends a character range would have to round it to whole
 * lines anyway - in a second place, differently. Whole module text back, for the reason rename
 * gives: the add-in writes modules.
 */
export interface ExtractMethodParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** First selected line, 1-based and inclusive. */
    startLine: number;
    /** Last selected line, 1-based and inclusive. */
    endLine: number;
    /** What the new procedure is called. */
    newName: string;
    moduleType?: string;
    documentType?: string;
}

export interface ExtractMethodResult {
    /** The module the extraction rewrites. Absent when it was refused. */
    module?: string;
    /** What that module says afterwards, whole. */
    source?: string;
    /** The new procedure's name, so the surface can say what it made. */
    procedure?: string;
    /** The header it was given, which is the part a developer checks first. */
    signature?: string;
    /** The procedure the statements came out of. */
    from?: string;
    /** Present when nothing was extracted, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * textDocument/implementInterface: a class's own text with a stub for every member of an interface
 * it declares and has not written yet.
 *
 * One module, because an implementation lives entirely in the class that promised it. Whole text
 * back, for the reason rename gives.
 */
export interface ImplementInterfaceParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** Which interface, when the module declares more than one. Every one it declares otherwise. */
    interfaceName?: string;
    moduleType?: string;
    documentType?: string;
}

export interface ImplementInterfaceResult {
    /** The module the stubs are written into. Absent when it was refused. */
    module?: string;
    /** What that module says afterwards, whole. */
    source?: string;
    /** The interfaces answered, so the surface can say whose members these are. */
    interfaces?: string[];
    /** The members written, by the name each stub carries. */
    added?: string[];
    /** Present when nothing was written, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * workspace/introduceParameter: a local turned into a parameter, with every call site given the
 * value it used to be assigned.
 *
 * MODULES, plural: the procedure's own, and everything that calls it.
 */
export interface IntroduceParameterParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset of the local's name. */
    offset: number;
    moduleType?: string;
    documentType?: string;
}

export interface IntroduceParameterResult {
    /** Every module the change rewrites. Empty when refused. */
    modules: { module: string; source: string }[];
    /** The name that is now a parameter. */
    parameter?: string;
    /** The type it was declared as, carried onto the parameter. */
    type?: string;
    /** The value the call sites now pass. */
    value?: string;
    /** The procedure whose signature grew. */
    procedure?: string;
    /** How many call sites were given the argument. */
    callSites?: number;
    /** Present when nothing changed, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * workspace/moveToModule: a procedure taken out of one standard module and put into another, with
 * every call site that named the old module rewritten to name the new one.
 *
 * MODULES, plural, like a rename: the source, the target, and anything holding a qualified call.
 */
export interface MoveToModuleParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset anywhere inside the procedure to move. */
    offset: number;
    /** The module it is moving to, by name. */
    targetModule: string;
    moduleType?: string;
    documentType?: string;
}

export interface MoveToModuleResult {
    /** Every module the move rewrites, with what it says afterwards. Empty when refused. */
    modules: { module: string; source: string }[];
    /** The procedure that moved. */
    moved?: string;
    from?: string;
    to?: string;
    /** How many qualified call sites were repointed, for the summary the surface shows. */
    requalified?: number;
    /** Present when nothing moved, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * textDocument/inlineVariable: a local replaced by what it was assigned, its declaration and its
 * assignment taken away.
 *
 * An offset rather than a span: the caret is on the name, and which name it is decides everything.
 * Whole module text back, for the reason rename gives.
 */
export interface InlineVariableParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset of the name being inlined. */
    offset: number;
    moduleType?: string;
    documentType?: string;
}

export interface InlineVariableResult {
    /** The module rewritten. Absent when it was refused. */
    module?: string;
    /** What that module says afterwards, whole. */
    source?: string;
    /** The name that is gone. */
    variable?: string;
    /** What stands in its place now. */
    value?: string;
    /** How many uses it replaced, for the summary the surface shows. */
    replaced?: number;
    /** Present when nothing was inlined, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * textDocument/extractVariable: a selected expression given a name, declared and assigned above
 * the statement it came from.
 *
 * OFFSETS rather than lines, unlike Extract Method: an expression is part of a line, and rounding
 * a selection to whole lines is exactly what this must not do. Whole module text back, for the
 * reason rename gives.
 */
export interface ExtractVariableParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** UTF-16 offset where the selected expression starts. */
    startOffset: number;
    /** UTF-16 offset just past where it ends. */
    endOffset: number;
    /** What the new variable is called. */
    newName: string;
    moduleType?: string;
    documentType?: string;
}

export interface ExtractVariableResult {
    /** The module rewritten. Absent when it was refused. */
    module?: string;
    /** What that module says afterwards, whole. */
    source?: string;
    /** The variable's name. */
    variable?: string;
    /** The type it was declared as, from the analyzer rather than from a guess. */
    type?: string;
    /** Whether its assignment needed `Set`, which is the other half of that answer. */
    isObject?: boolean;
    /** The expression it now holds, for the summary the surface shows. */
    expression?: string;
    /** Present when nothing was extracted, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * textDocument/encapsulateField: a public module variable turned into a private one behind a
 * property pair that keeps the variable's name.
 *
 * One module and no call sites, because the name does not change: what used to reach the variable
 * reaches the property. Whole text back, for the reason rename gives.
 */
export interface EncapsulateFieldParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    /** The variable to encapsulate, by name. */
    fieldName: string;
    moduleType?: string;
    documentType?: string;
}

export interface EncapsulateFieldResult {
    /** The module rewritten. Absent when it was refused. */
    module?: string;
    /** What that module says afterwards, whole. */
    source?: string;
    /** The name that is now a property. */
    field?: string;
    /** The private variable it now stands in front of. */
    backingField?: string;
    /** The two members written, for the summary the surface shows. */
    accessors?: string[];
    /** Present when nothing was written, saying why in words a developer can act on. */
    refused?: string;
}

/**
 * textDocument/refactorings: which of the refactorings the lightbulb would offer at a caret or a
 * selection would actually go through, asked before any of them is offered.
 *
 * THE LIGHTBULB USED TO GUESS. The page offered Inline and Make-a-parameter on any word, Move on
 * any caret and Extract on any selection, and the planner's refusal arrived only after the entry
 * was chosen - so the bulb lit on `End Function` to offer inlining a keyword (the owner's
 * screenshot, 2026-09-10). The page still decides what shape of refactoring a caret or a
 * selection could mean; this runs each one's own planner without keeping the result, and the
 * entry is offered only when the planner would go through.
 *
 * Read-only, and one round trip for every candidate the caret raises. A planner that needs a name
 * the developer has not typed yet - Extract Method and Extract Variable ask for one in a dialog -
 * is tried with a fresh name nobody uses, so the verdict is about the selection and never about a
 * name. Move to Module is asked whether ANY other standard module would take the procedure, since
 * its entry asks for the destination.
 */
export type RefactoringCandidate =
    | { kind: 'inlineVariable'; offset: number }
    | { kind: 'introduceParameter'; offset: number }
    | { kind: 'moveToModule'; offset: number }
    | { kind: 'extractVariable'; startOffset: number; endOffset: number }
    | { kind: 'extractMethod'; startLine: number; endLine: number }
    | { kind: 'encapsulateField'; fieldName: string }
    | { kind: 'implementInterface'; interfaceName: string };

export interface RefactoringsParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    moduleType?: string;
    documentType?: string;
    /** What the caret or selection could mean, in the order the lightbulb would list them. */
    candidates: RefactoringCandidate[];
}

/** One candidate's answer, at the candidate's own position in the request. */
export interface RefactoringVerdict {
    kind: string;
    /** Null when the refactoring would go through as asked; the planner's own refusal otherwise. */
    refused: string | null;
}

export interface RefactoringsResult {
    verdicts: RefactoringVerdict[];
}

/**
 * workspace/renameModule: the new text of every module that mentions a module being renamed.
 *
 * The module's own name is not in its text - it belongs to the component, which the add-in
 * renames through the object model. This works out only what the OTHER modules must say
 * afterwards, so the add-in can compute everything before it changes anything.
 */
export interface RenameModuleParams {
    projectId: string;
    /** The module being renamed, by its current name. */
    moduleName: string;
    newName: string;
}

/**
 * textDocument/semanticTokens: the analysed colouring of a whole module - which identifiers name
 * types, which kind of type each names, which are host globals nothing has shadowed, and which
 * are resolved method calls on a form's designer-declared controls (xlide_vscode#20). Same
 * liveness rule as completion.
 */
export interface SemanticTokensParams {
    projectId: string;
    moduleName: string;
    /** The module text, when sent; the engine's live copy from didChange otherwise. */
    source?: string;
    moduleType?: string;
    documentType?: string;
}

/**
 * One coloured span. The type is the analyzer's own vocabulary - class, enum, struct, type,
 * variable - and the modifiers are the standard semantic-token ones, of which only
 * `defaultLibrary` is used, for host globals. Offsets into the request's source.
 */
export interface SemanticTokenPayload {
    start: number;
    end: number;
    type: string;
    modifiers?: string[];
}

export interface SemanticTokensResult {
    /** In position order: the surface encodes them as deltas, so the order is the contract. */
    tokens: SemanticTokenPayload[];
}

/**
 * textDocument/outline: a module's procedures, in declaration order. The source is optional:
 * present for the module being edited (the liveness rule), absent to use the seeded copy, which
 * is how the tree asks about modules that are not open.
 */
export interface OutlineParams {
    projectId: string;
    moduleName: string;
    source?: string;
    moduleType?: string;
    documentType?: string;
}

/** One symbol in a module's outline, with optional visibility, detail, endLine, and child symbols. */
export interface OutlineProcedure {
    name: string;
    kind: string;
    line: number;
    endLine?: number;
    visibility?: string;
    detail?: string;
    children?: OutlineProcedure[];
}

export interface OutlineResult {
    procedures: OutlineProcedure[];
    /** Full hierarchical module outline (procedures, enums, types, constants, variables, events, declares). */
    symbols?: OutlineProcedure[];
}

/** textDocument/codeObjects: the objects a module can handle events of, for the code window's lists (#101). */
export type CodeObjectsParams = OutlineParams;

/** One event an object raises, with its parameters as a handler must declare them. */
export interface CodeObjectEvent {
    name: string;
    params: string;
}

/**
 * One object of the Object list: the prefix its handlers take, the events it raises, and the
 * one whose handler the native editor writes when the object itself is picked.
 */
export interface CodeObject {
    name: string;
    events: CodeObjectEvent[];
    defaultEvent: string;
}

export interface CodeObjectsResult {
    objects: CodeObject[];
}

/**
 * textDocument/didChange: the live text of a module, kept engine-side so requests can carry an
 * offset and nothing else. A full source replaces; edits apply to what is held, offsets into
 * the text as it stood, in the bottom-up order the editor reports them. A notification: no id,
 * no answer, ordered with everything else on the pipe.
 */
export interface DidChangeParams {
    projectId: string;
    moduleName: string;
    source?: string;
    edits?: TextEditPayload[];
    /** The module's length on the surface once the edits apply; a live copy that disagrees is dropped. */
    length?: number;
}

/**
 * workspace/search: find text across the modules the engine holds. Scope narrows by project
 * and module; the engine searches its live text where it has one, seeded text otherwise.
 */
export interface SearchParams {
    scope: 'module' | 'project' | 'all';
    projectId?: string;
    module?: string;
    query: string;
    matchCase?: boolean;
    wholeWord?: boolean;
    /** The query is a regular expression (JavaScript's, with `m` and `u`). */
    regex?: boolean;
    /** Ignore matches that overlap comments or string literals. */
    codeOnly?: boolean;
    /** Adapt each replacement to the matched text's capitalization pattern. */
    preserveCase?: boolean;
    /**
     * What each match is to become. When given, every match carries its own `replacement`,
     * with a pattern's `$1`, `$&`, `$$`, `\n` and `\t` already worked out, so whoever applies
     * it needs no expression engine of its own.
     */
    replacement?: string;
}

/**
 * One hit: where, and the line it starts on, trimmed for the results list.
 *
 * Positions are one-based lines and columns of the module's text. A match can span lines:
 * `endLine` and `endColumn` say where it stops (the column after its last character), and
 * `matched` is its text with `\n` for each line end, which is what an applier checks the
 * module still says before it writes.
 */
export interface SearchMatchPayload {
    projectId: string;
    module: string;
    line: number;
    column: number;
    /** The match's length on its first line: what a click on the row selects. */
    length: number;
    preview: string;
    endLine: number;
    endColumn: number;
    matched: string;
    replacement?: string;
}

export interface SearchResult {
    matches: SearchMatchPayload[];
    truncated: boolean;
    /**
     * The query was asked as a pattern and could not be run: it does not parse, or it ran
     * past the time a pattern is given (one that backtracks without end).
     */
    invalid?: boolean;
}

/*
 * knowledge/objectModel and knowledge/analyzer: what the language service KNOWS, as data.
 * Product knowledge, not project state - both answer before any project is opened, so an
 * agent can learn the terrain before touching anything.
 */

export interface KnowledgeModelParams {
    /** A type to expand - as written in code, qualified, or through the model's aliases. */
    type?: string;
}

/** One type in the bare inventory: enough to decide whether to ask for its members. */
export interface KnowledgeModelTypeRow {
    name: string;
    displayName: string;
    members: number;
    /** True only when the member list is complete enough to prove a member absent. */
    exhaustive: boolean;
}

export interface KnowledgeModelMemberRow {
    name: string;
    kind?: string;
    returns?: string;
    signature?: string;
    /** The reference doc's one-line summary, when the model carries one. */
    doc?: string;
    /** The type library marks it hidden or restricted; present only when true (#56). */
    hidden?: boolean;
}

export interface KnowledgeModelResult {
    /** The host this engine was told it is running in (project/open's token). */
    host: string;
    /** Whether that host has an object model wired at all. */
    known: boolean;
    note?: string;
    source?: string;
    typeCount?: number;
    types?: KnowledgeModelTypeRow[];
    /** Host-injected global identifier -> qualified type. */
    globals?: Record<string, string>;
    aliasCount?: number;
    constantCount?: number;
    /** The expanded type, when the request named one. */
    type?: {
        name: string;
        displayName: string;
        exhaustive: boolean;
        memberCount: number;
        members: KnowledgeModelMemberRow[];
    };
}

export interface KnowledgeAnalyzerRuleRow {
    /** The catalogue key, stable across releases. */
    key: string;
    /** The code shown on the diagnostic itself. */
    code: string;
    title: string;
    severity: string;
    category: string;
    /** compile-error against deterministic runtime error and the rest. */
    kind: string;
    /** True when the rule mirrors a VBE compile failure. */
    compileEquivalent: boolean;
    confidence: string;
    /** The MS-VBAL section (or other authority) the rule enforces. */
    spec?: string;
    /** True when the rule needs the whole project, not a single module. */
    wholeProject?: boolean;
}

export interface KnowledgeAnalyzerResult {
    ruleCount: number;
    categories: string[];
    rules: KnowledgeAnalyzerRuleRow[];
}

export interface PowerQueryGraphInput {
    name: string;
    dependencies: string[];
}

export interface PowerQueryBatchItem {
    name: string;
    formula: string;
}

export interface PowerQueryAnalyzeParams {
    formula?: string;
    queries?: PowerQueryBatchItem[];
    graph?: PowerQueryGraphInput[];
    includeColumns?: boolean;
}

export interface PowerQueryDiagnosticRow {
    code: string;
    severity: 'error' | 'warning' | 'info';
    message: string;
    start: number;
    end: number;
    startLine: number;
    startColumn: number;
    endLine: number;
    endColumn: number;
    suggestion?: string;
}

export interface PowerQueryGraphCycleRow {
    queryName: string;
    cycle: string[];
    message: string;
}

export interface PowerQueryAnalyzeResult {
    source: 'upstream';
    diagnostics: PowerQueryDiagnosticRow[];
    errorCount: number;
    warningCount: number;
    infoCount: number;
    byQuery?: Record<string, PowerQueryDiagnosticRow[]>;
    cycles: PowerQueryGraphCycleRow[];
    columns: string[];
}

export interface PowerQueryFormatParams {
    formula: string;
}

export interface PowerQueryFormatResult {
    source: 'upstream';
    formatted: string;
}

/** workspace/setLocale: switches the active analyzer and engine message catalogs. */
export interface SetLocaleParams {
    locale: string;
    /** Optional in-memory shared analyzer catalog override (`locales/<lang>.json`). */
    messages?: Record<string, string> | null;
    /** Optional in-memory engine UI catalog override (`locales/ui.<lang>.json`). */
    uiMessages?: Record<string, string> | null;
}

export interface SetLocaleResult {
    locale: string;
    loadedKeys: number;
}
