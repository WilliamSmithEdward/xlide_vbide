import * as monaco from "monaco-editor/editor/editor.api.js";
import { computeVbaFoldingRanges } from "./vbafolding.js";

export const VBA_LANGUAGE_ID = "vba";

// VBA is case insensitive. The Monarch tokenizer is told so with `ignoreCase`, which also makes
// the `@keywords` case-block match without lowering every entry here.
/**
 * Canonical spelling of every keyword.
 *
 * VBA is case insensitive and its own editor respells keywords as they are typed, so a module
 * that has been through it is consistent. This list is what "consistent" means here, and the
 * formatter uses it as well as the tokenizer.
 */
export const CANONICAL_KEYWORDS: readonly string[] = [
  "Sub",
  "Function",
  "End",
  "If",
  "Then",
  "Else",
  "ElseIf",
  "For",
  "Next",
  "Do",
  "Loop",
  "While",
  "Wend",
  "Select",
  "Case",
  "Dim",
  "Set",
  "Let",
  "Const",
  "Public",
  "Private",
  "Friend",
  "Static",
  "Option",
  "Explicit",
  "On",
  "Error",
  "Resume",
  "GoTo",
  "With",
  "Property",
  "Get",
  "Class",
  "Type",
  "Enum",
  "Event",
  "Declare",
  "PtrSafe",
  "ByVal",
  "ByRef",
  "Optional",
  "ParamArray",
  "As",
  "New",
  "Nothing",
  "True",
  "False",
  "Null",
  "Empty",
  "And",
  "Or",
  "Not",
  "Xor",
  "Mod",
  "Is",
  "Like",
  "To",
  "Step",
  "Each",
  "In",
  "Exit",
  "Call",
  "RaiseEvent",
  "Implements",
  "WithEvents",
  "Preserve",
  "ReDim",
  "Erase",
  "Stop",
  "Debug",
  "Me",
];

// The classification below is the companion editor's TextMate grammar, re-expressed as a
// Monarch tokenizer, and its colours in theme.ts are what that grammar renders as over there:
// every keyword one colour, declaration names and calls another, types a third, the language's
// literal values a fourth, ordinary identifiers a fifth. The two products should read the same
// module the same way at a glance.

/**
 * The language's own OBJECTS, painted as types.
 *
 * `Debug` and `Err` are predefined objects you call members on, which is what a class looks like
 * from the caller's side, so they take the colour this theme gives a type. It is also what tells
 * them apart from the members hanging off them: `Debug.Print` reads as a thing and an action, the
 * way `Application.Version` reads as a thing and a property.
 *
 * `Err` is in BUILTIN_FUNCTIONS as well, because `Err` is genuinely both: the object, and the
 * `Err()` function of old code. The object wins here, since the sets ahead of the functions decide
 * first, and an `Err.Number` is what anybody writing VBA in this decade means.
 */
const BUILTIN_OBJECTS: string[] = ["Debug", "Err"];

/**
 * Members of those objects that are METHODS rather than properties, painted as calls.
 *
 * Small and exact on purpose. A plain `.Something` cannot be told from a property by any rule a
 * tokenizer has - `Application.Version` is a property and `Debug.Print` is a method, and both are
 * a dot and a word - so the only members painted as calls are the ones the language defines and
 * this list names. Everything else stays an ordinary member.
 */
const BUILTIN_METHODS: string[] = ["Print", "Assert", "Raise", "Clear"];

/**
 * Every word the grammar paints as a keyword, canonical list included.
 *
 * MINUS THE OBJECTS. `Debug` is in CANONICAL_KEYWORDS because the formatter respells it -
 * `debug.print` becomes `Debug.Print` - and that list is about SPELLING. Spreading it into the
 * colouring set turned it into a claim about what kind of word it is, and painted the intrinsic
 * debug object the colour of an If.
 */
const TOKEN_KEYWORDS: string[] = [
  ...CANONICAL_KEYWORDS.filter((word) => !BUILTIN_OBJECTS.includes(word)),
  "Eqv",
  "Imp",
  "TypeOf",
  "AddressOf",
  "Lib",
  "Alias",
  "Spc",
  "Any",
  "Shared",
  "Base",
  "Compare",
  "Attribute",
  "Write",
  "Seek",
  "Lock",
  "Unlock",
  "Put",
  "Open",
  "Close",
  "Input",
  "Print",
  "LSet",
  "RSet",
  "GoSub",
  "Return",
  "DefBool",
  "DefByte",
  "DefCur",
  "DefDate",
  "DefDbl",
  "DefDec",
  "DefInt",
  "DefLng",
  "DefLngLng",
  "DefLngPtr",
  "DefObj",
  "DefSng",
  "DefStr",
  "DefVar",
];

/** The built-in type names, painted as types wherever they appear. */
const BUILTIN_TYPES: string[] = [
  "Boolean",
  "Byte",
  "Integer",
  "Long",
  "LongLong",
  "LongPtr",
  "Single",
  "Double",
  "Currency",
  "Date",
  "String",
  "Variant",
  "Object",
];

/** Literal values and intrinsic constants, painted as constants. */
const LANGUAGE_CONSTANTS: string[] = [
  "True",
  "False",
  "Nothing",
  "Null",
  "Empty",
  "vbCrLf",
  "vbCr",
  "vbLf",
  "vbNewLine",
  "vbTab",
  "vbNullString",
  "vbNullChar",
  "vbBack",
  "vbFormFeed",
  "vbVerticalTab",
  "vbBlack",
  "vbRed",
  "vbGreen",
  "vbYellow",
  "vbBlue",
  "vbMagenta",
  "vbCyan",
  "vbWhite",
  "vbOKOnly",
  "vbOKCancel",
  "vbAbortRetryIgnore",
  "vbYesNoCancel",
  "vbYesNo",
  "vbRetryCancel",
  "vbCritical",
  "vbQuestion",
  "vbExclamation",
  "vbInformation",
  "vbDefaultButton1",
  "vbDefaultButton2",
  "vbDefaultButton3",
  "vbApplicationModal",
  "vbSystemModal",
  "vbOK",
  "vbCancel",
  "vbAbort",
  "vbRetry",
  "vbIgnore",
  "vbYes",
  "vbNo",
  "vbString",
  "vbBinaryCompare",
  "vbTextCompare",
  "xlUp",
  "xlDown",
  "xlToLeft",
  "xlToRight",
  "xlValues",
  "xlFormulas",
  "xlComments",
  "xlWhole",
  "xlPart",
  "xlByRows",
  "xlByColumns",
  "xlNext",
  "xlPrevious",
  "xlCellTypeLastCell",
  "xlCellTypeBlanks",
  "xlShiftUp",
  "xlShiftToLeft",
  "xlShiftDown",
  "xlShiftToRight",
];

/** Names whose value is the language itself: `Me`. Painted with the constants. */
const LANGUAGE_VALUES: string[] = ["Me"];

/** The VBA standard library's functions, painted as calls wherever they appear. */
const BUILTIN_FUNCTIONS: string[] = [
  "Abs",
  "Array",
  "Asc",
  "AscB",
  "AscW",
  "Atn",
  "CBool",
  "CByte",
  "CCur",
  "CDate",
  "CDbl",
  "CDec",
  "Choose",
  "Chr",
  "ChrB",
  "ChrW",
  "CInt",
  "CLng",
  "CLngLng",
  "CLngPtr",
  "Cos",
  "CreateObject",
  "CSng",
  "CStr",
  "CurDir",
  "CVar",
  "CVErr",
  "DateAdd",
  "DateDiff",
  "DatePart",
  "DateSerial",
  "DateValue",
  "Day",
  "DDB",
  "Dir",
  "DoEvents",
  "Environ",
  "EOF",
  "Err",
  "Exp",
  "FileAttr",
  "FileCopy",
  "FileDateTime",
  "FileLen",
  "Filter",
  "Fix",
  "Format",
  "FormatCurrency",
  "FormatDateTime",
  "FormatNumber",
  "FormatPercent",
  "FreeFile",
  "FV",
  "GetAttr",
  "GetObject",
  "GetSetting",
  "Hex",
  "Hour",
  "IIf",
  "IMEStatus",
  "InputBox",
  "InStr",
  "InStrB",
  "InStrRev",
  "Int",
  "IPmt",
  "IRR",
  "IsArray",
  "IsDate",
  "IsEmpty",
  "IsError",
  "IsMissing",
  "IsNull",
  "IsNumeric",
  "IsObject",
  "Join",
  "LBound",
  "LCase",
  "Left",
  "LeftB",
  "Len",
  "LenB",
  "Loc",
  "LOF",
  "Log",
  "LTrim",
  "Mid",
  "MidB",
  "Minute",
  "MIRR",
  "Month",
  "MonthName",
  "MsgBox",
  "Now",
  "NPer",
  "NPV",
  "Oct",
  "Partition",
  "Pmt",
  "PPmt",
  "PSet",
  "PV",
  "QBColor",
  "Randomize",
  "Rate",
  "Replace",
  "RGB",
  "Right",
  "RightB",
  "Rnd",
  "Round",
  "RTrim",
  "Scale",
  "Second",
  "Sgn",
  "Shell",
  "Sin",
  "SLN",
  "Space",
  "Split",
  "Sqr",
  "Str",
  "StrComp",
  "StrConv",
  "StrReverse",
  "Switch",
  "SYD",
  "Tan",
  "Time",
  "Timer",
  "TimeSerial",
  "TimeValue",
  "Trim",
  "TypeName",
  "UBound",
  "UCase",
  "Val",
  "VarType",
  "Weekday",
  "WeekdayName",
  "Year",
];

/**
 * The tokenizer, built around what the project itself declares. The companion editor gets this
 * knowledge from its semantic tokens; here the engine sends the project's words - names that
 * denote types, names that denote procedures - and the tokenizer is rebuilt around them, which
 * is what lets `ROneCOne.Create(...)` read as a type and a call while `values(index, 1)` stays
 * a variable.
 *
 * Exported for test/tokenizer.mjs, which runs it through monaco's own Monarch compiler and lexer.
 */
export function buildVbaMonarch(
  projectTypes: readonly string[],
  projectProcedures: readonly string[],
): monaco.languages.IMonarchLanguage {
  return {
    ignoreCase: true,

    /*
     * COMPILES EVERY RULE BELOW WITH THE `u` FLAG, which is what makes \p{L} mean a letter rather
     * than a literal 'p{L}'. Monarch reads this: `flags = (ignoreCase ? 'i' : '') + (unicode ? 'u' : '')`.
     *
     * Without it every declaration rule stopped at the first accented letter, so a name was painted
     * in two pieces: measured 2026-08-09, `RécordAccent` rendered teal as far as the accent and then
     * light blue, and `CalculérName` yellow then light blue, while their ASCII neighbours were one
     * colour throughout.
     */
    unicode: true,

    /**
     * A VBA identifier, for the rules below to share rather than spell out a dozen times. Monarch
     * inlines an `@name` reference into the rule's own regex, so this is the same pattern the
     * analyzer uses, in the same places the ASCII one used to be.
     */
    // The `u` here is for the TYPE CHECKER, which reads the literal as written. Monarch takes
    // `.source` and recompiles with its own flags (monarchCompile.js:83), so the flag on the
    // literal never reaches the tokenizer; `unicode: true` above is what actually sets it.
    identifier: /[\p{L}_][\p{L}\p{M}\p{N}_]*/u,

    /** One character that CONTINUES a name, for the lookaheads that ask "is the name over yet". */
    identifierTail: /[\p{L}\p{M}\p{N}_]/u,

    defaultToken: "",
    tokenPostfix: ".vba",
    keywords: TOKEN_KEYWORDS,
    builtinObjects: BUILTIN_OBJECTS,
    builtinMethods: BUILTIN_METHODS,
    builtinTypes: BUILTIN_TYPES,
    languageConstants: LANGUAGE_CONSTANTS,
    languageValues: LANGUAGE_VALUES,
    builtinFunctions: BUILTIN_FUNCTIONS,
    projectTypes: projectTypes as string[],
    projectProcedures: projectProcedures as string[],

    tokenizer: {
      root: [
        // Rem is a statement level comment. It is matched before identifiers so `Rem` never
        // tokenizes as a plain word; `\b` keeps `Remaining` out of it.
        //
        // A COMMENT ENDING IN ` _` RUNS ON THROUGH THE NEXT LINE (MS-VBAL 3.3.1). The VBE takes
        // that line as comment text however much it looks like code, and so does the analyzer
        // since 10.7.1 (its #82). This coloured only the first line, so an `End Sub` carried by a
        // comment painted as a keyword while nothing else treated it as one (2026-09-23). The
        // underscore needs whitespace before it, as a code continuation's does: `' note_` ends.
        [/rem\b.*\s_[ \t]*$/, { token: "comment", next: "@carriedComment" }],
        [/rem\b.*$/, "comment"],
        // Custom foldable region directives ('@Region, '@End Region, '#region, '#endregion) (#550).
        // Use [@] so Monarch does not interpret @Region/@End as language attribute references.
        [
          /('(?!'')[ \t]*)([@]End[ \t]*Region|[@]Region|#end[ \t]*region|#region)(?=$|[^A-Za-z0-9_])(.*)$/,
          ["comment", "comment.annotation", "comment"],
        ],
        // Rubberduck annotations ('@EntryPoint, '@Folder, etc.) and XLIDE directives ('@xlide-*).
        [
          /('(?!'')[ \t]*)(@[A-Za-z][A-Za-z0-9-]*)(?=$|[\s(:])(.*\s_[ \t]*)$/,
          ["comment", "comment.annotation", { token: "comment", next: "@carriedComment" }],
        ],
        [
          /('(?!'')[ \t]*)(@[A-Za-z][A-Za-z0-9-]*)(?=$|[\s(:])(.*)$/,
          ["comment", "comment.annotation", "comment"],
        ],
        // Structured comment tags ('TODO, 'BUG, 'FIXME, 'NOTE, 'HACK, 'TAG, with optional |Category|Subcategory) (#352).
        [
          /('(?!'')[ \t]*)(bug(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*\s_[ \t]*)$/,
          ["comment", "comment.tag.bug", { token: "comment", next: "@carriedComment" }],
        ],
        [
          /('(?!'')[ \t]*)(bug(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*)$/,
          ["comment", "comment.tag.bug", "comment"],
        ],
        [
          /('(?!'')[ \t]*)(fixme(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*\s_[ \t]*)$/,
          ["comment", "comment.tag.fixme", { token: "comment", next: "@carriedComment" }],
        ],
        [
          /('(?!'')[ \t]*)(fixme(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*)$/,
          ["comment", "comment.tag.fixme", "comment"],
        ],
        [
          /('(?!'')[ \t]*)(hack(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*\s_[ \t]*)$/,
          ["comment", "comment.tag.hack", { token: "comment", next: "@carriedComment" }],
        ],
        [
          /('(?!'')[ \t]*)(hack(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*)$/,
          ["comment", "comment.tag.hack", "comment"],
        ],
        [
          /('(?!'')[ \t]*)(note(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*\s_[ \t]*)$/,
          ["comment", "comment.tag.note", { token: "comment", next: "@carriedComment" }],
        ],
        [
          /('(?!'')[ \t]*)(note(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*)$/,
          ["comment", "comment.tag.note", "comment"],
        ],
        [
          /('(?!'')[ \t]*)((?:todo|tag)(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*\s_[ \t]*)$/,
          ["comment", "comment.tag", { token: "comment", next: "@carriedComment" }],
        ],
        [
          /('(?!'')[ \t]*)((?:todo|tag)(?:\|[^\s|:]+){0,2})(?=$|[\s:])(.*)$/,
          ["comment", "comment.tag", "comment"],
        ],
        [/'.*\s_[ \t]*$/, { token: "comment", next: "@carriedComment" }],
        [/'.*$/, "comment"],

        // Conditional compilation directives, before the date literal can eat their #.
        [/^(\s*)(#\s*(?:If|ElseIf|Else|End\s+If|EndIf|Const))\b/, ["", "keyword"]],

        // Date literal. Bounded to a single line.
        [/#[^#\n]*#/, "number.date"],

        // Radix prefixes must precede the `&` operator rule and the plain number rules.
        [/&[hH][0-9a-fA-F]+&?/, "number.hex"],
        [/&[oO][0-7]+&?/, "number.octal"],

        [/[ \t\r\n]+/, ""],

        // Line continuation: whitespace already consumed above, so the underscore sits at the
        // current offset and only counts when nothing but whitespace follows it.
        [/_[ \t]*$/, "keyword.continuation"],

        // Floats before integers, exponents before both. VBA allows D as an exponent marker
        // (Double literals) and the trailing type-declaration characters !#@&%.
        [/\d*\.\d+(?:[eEdD][-+]?\d+)?[!#@&%]?/, "number.float"],
        [/\d+\.(?![.\w])(?:[eEdD][-+]?\d+)?[!#@&%]?/, "number.float"],
        [/\d+[eEdD][-+]?\d+[!#@&%]?/, "number.float"],
        [/\d+[!#@&%]?/, "number"],

        // Option's argument has its own colour, the way the grammar scopes it apart.
        [
          /(Option)(\s+)(Explicit|Base|Compare|Private\s+Module)\b/,
          ["keyword", "", "keyword.option"],
        ],

        // Declaration names: what follows the declaring keyword is the declared thing, and it
        // is painted as one. Order matters: these run before the general word rule below.
        [/\b(Sub|Function)(\s+)(@identifier)/, ["keyword", "", "function"]],
        [
          /\b(Property)(\s+)(Get|Let|Set)(\s+)(@identifier)/,
          ["keyword", "", "keyword", "", "function"],
        ],
        [/\b(Event)(\s+)(@identifier)/, ["keyword", "", "function"]],
        [/\b(Implements)(\s+)(@identifier)/, ["keyword", "", "type"]],
        [/\b(Type|Enum)(\s+)(@identifier)/, ["keyword", "", "type"]],

        // What follows As or New names a type, built-in or the project's own.
        [/\b(As|New)(\s+)(@identifier(?:\.@identifier)*)/, ["keyword", "", "type"]],

        // A statement that starts with a bare name is a call: `InternalBeginAsyncOpen`,
        // `RequireDbConnection Me, "..."`. A name being assigned, labelled, or dotted is not.
        [
          /^(\s*)(@identifier)(?!@identifierTail)(?!\s*[=:.(])/,
          [
            "",
            {
              cases: {
                "@keywords": "keyword",
                "@languageConstants": "constant",
                "@languageValues": "constant",
                "@builtinTypes": "type",
                "@builtinFunctions": "function",
                "@default": "function",
              },
            },
          ],
        ],

        /*
         * AFTER A DOT, A KEYWORD IS NOT A KEYWORD. There is no VBA construct where `.Print` is the
         * Print statement, or `.Close` the Close statement: the dot makes the next word a member,
         * always, and nothing else can follow it.
         *
         * This used to consult `@keywords` first and keep what the comment called the grammar's
         * quirk, so `Debug.Print`, `wb.Close`, `Workbooks.Open` and `.Type` all painted the colour of
         * an If. That is not a considered rule over there either: TextMate matches its keyword
         * pattern by position and its member pattern comes later in the file, so the keyword wins and
         * saying "except after a dot" costs a lookbehind on every keyword. This tokenizer has an
         * explicit member rule and can simply not ask (the developer, 2026-08-09).
         *
         * A member with an argument list is a call. A plain member is a member unless the language
         * says otherwise, which only BUILTIN_METHODS does: a property and a method are both a dot
         * and a word, so anything wider would paint `Application.Version` as a call.
         */
        [/(\.)(@identifier)(?=\s*\()/, ["delimiter", "function"]],
        /*
         * A QUALIFIED MEMBER THE PROJECT DECLARES AS A PROCEDURE IS A CALL, parentheses or not.
         *
         * This rule did not consult `@projectProcedures`, while both the rule above it (a member
         * with an argument list) and the bare-word rule below it do. So one procedure was painted
         * two ways: `Helpers.Total(1)` read as a call and `Helpers.Recalculate "x"` as an ordinary
         * identifier, and the second of those is how EVERY Sub call with arguments looks in VBA,
         * where a Sub takes its arguments without parentheses. Spotted on screen, 2026-08-09.
         *
         * THE TRADE, which is the same one the other two rules already make: a project procedure
         * whose name matches a library member paints that member as a call, so a project Sub named
         * `Value` would colour `Range.Value` yellow. The tokenizer is a heuristic built from the
         * words the engine sends, and accepting that here rather than above it is what makes one
         * procedure look like one thing.
         */
        [
          /(\.)(@identifier)/,
          [
            "delimiter",
            {
              cases: {
                "@languageConstants": "constant",
                "@builtinMethods": "function",
                "@projectProcedures": "function",
                "@default": "identifier",
              },
            },
          ],
        ],

        // A name with an argument list is a call when the project (or the runtime) declares a
        // procedure by that name, and stays a variable otherwise: array indexing wears the same
        // parentheses, and `values(index, 1)` is data, not a call.
        [
          /(@identifier)(?=\s*\()/,
          {
            cases: {
              "@keywords": "keyword",
              "@languageConstants": "constant",
              "@languageValues": "constant",
              "@builtinTypes": "type",
              "@projectTypes": "type",
              "@builtinFunctions": "function",
              "@projectProcedures": "function",
              "@default": "identifier",
            },
          },
        ],

        // Every word that remains: constants, types, built-ins, keywords, then identifiers.
        [
          /@identifier/,
          {
            cases: {
              "@languageConstants": "constant",
              "@languageValues": "constant",
              "@builtinTypes": "type",
              // BEFORE the functions: `Err` is in both lists, because it is genuinely both the object
              // and the old `Err()` function, and the object is what anybody means now.
              "@builtinObjects": "type",
              "@projectTypes": "type",
              "@builtinFunctions": "function",
              "@projectProcedures": "function",
              "@keywords": "keyword",
              "@default": "identifier",
            },
          },
        ],

        // A foreign name is an identifier wearing brackets.
        [/\[[^\]\n]+\]/, "identifier"],

        // VBA string literals never span lines: a lone opening quote at EOL stays on this line.
        [/"$/, "string.quote"],
        [/"/, { token: "string.quote", bracket: "@open", next: "@string" }],

        [/[()]/, "@brackets"],
        [/[<>]=?|[-+*/\\^&=]|<>/, "operator"],
        [/[,;:.]/, "delimiter"],
      ],

      string: [
        // An unclosed string ends at EOL rather than bleeding @string into subsequent lines.
        [/""$/, { token: "string.escape", next: "@pop" }],
        [/[^"]+$/, { token: "string", next: "@pop" }],
        [/[^"]+/, "string"],
        // "" is the escaped quote; it must be tested before the closing quote.
        [/""/, "string.escape"],
        [/"/, { token: "string.quote", bracket: "@close", next: "@pop" }],
      ],

      // The lines a comment carries on to. Each is comment text end to end; one that ends in ` _`
      // carries it again, and the first that does not ends the run. An EMPTY line ends it too, as
      // it ends the VBE's: monarch visits an empty line once with nothing to match, and `.*$`
      // matching nothing there is what pops the state (test/tokenizer.mjs holds both cases).
      carriedComment: [
        [/.*\s_[ \t]*$/, "comment"],
        [/.*$/, { token: "comment", next: "@pop" }],
      ],
    },
  };
}

/** The words the tokenizer was last built around, so an unchanged push costs nothing. */
let appliedFactsKey = "\0";
let tokensProviderDisposable: monaco.IDisposable | null = null;

function installVbaMonarch(types: readonly string[], procedures: readonly string[]): void {
  // Register synchronously so TokenizationRegistry immediately updates active models; a Thenable
  // routes through registerFactory, which never re-resolves once the language is already loaded.
  const prior = tokensProviderDisposable;
  tokensProviderDisposable = monaco.languages.setMonarchTokensProvider(
    VBA_LANGUAGE_ID,
    buildVbaMonarch(types, procedures),
  );
  prior?.dispose();
}

/**
 * Rebuilds the tokenizer around the project's words. Open models re-tokenize on registration -
 * the whole module, on this thread - so the rebuild happens only when the words actually
 * changed: the lists arrive after every analysis pass, and they are almost always the same.
 */
export function updateVbaLanguageFacts(
  types: readonly string[],
  procedures: readonly string[],
): void {
  const key = `${types.join("\n")}\0${procedures.join("\n")}`;
  if (key === appliedFactsKey) {
    return;
  }

  appliedFactsKey = key;
  installVbaMonarch(types, procedures);
}

// The configuration below is the extension's own language-configuration JSON, transliterated:
// its patterns spell case-insensitivity as [Xx] character classes because JSON has no flags,
// and here they are the same expressions with /i. The behaviours are a contract shared with
// Smart Enter, and they should only change together.
export const vbaLanguageConfiguration: monaco.languages.LanguageConfiguration = {
  comments: {
    lineComment: "'",
  },
  brackets: [
    ["(", ")"],
    ["[", "]"],
  ],
  autoClosingPairs: [
    { open: "(", close: ")" },
    { open: "[", close: "]" },
    { open: '"', close: '"', notIn: ["string"] },
  ],
  surroundingPairs: [
    { open: "(", close: ")" },
    { open: "[", close: "]" },
    { open: '"', close: '"' },
  ],
  /*
   * VBA identifiers are letters, digits and underscore; the trailing type-declaration characters
   * are deliberately excluded so double click selects the bare name.
   *
   * LETTERS MEANS ANY LETTER, and this said [A-Za-z_] until 2026-08-09. Monaco's word pattern is
   * what getWordAtPosition uses, and that is what hover, go to definition, find references, rename
   * and double click all ask first - so an identifier carrying one accented letter was read as the
   * ASCII part before it and everything downstream looked up a name that does not exist. Measured
   * live: `Calculér` read back as `Calcul`, go to definition answered "0 definition(s)", and a
   * position inside `' Straße € déjà vu œuvre` had no word at all.
   *
   * Standalone `_` is VBA's line-continuation token (MS-VBAL 3.2.2), never an identifier: matching
   * a bare `_` as a word causes Monaco's quickSuggestions and word-based suggester to open
   * completions after `& _` (#650). Keep `_` valid inside identifiers (`my_var`) and on
   * multi-character underscore-prefixed names (`_Hidden` inside `[...]`, comments, or snippets).
   * It needs the `u` flag or \p{L} is read as a literal 'p{L}' and matches nothing; `g` is Monaco's
   * requirement, since it walks the line with lastIndex.
   */
  wordPattern: /[\p{L}][\p{L}\p{M}\p{N}_]*|_[\p{L}\p{M}\p{N}_]+/gu,

  indentationRules: {
    // Opens a block. `Declare [PtrSafe] Function` never matches: the line starts with Declare,
    // which is not among the modifiers. A one-line `If ... Then <stmt>` never matches: Then
    // must end the line, give or take a trailing comment. Closed single-line blocks such as
    // `Select Case x: Case 1: End Select`, `For i = 1 To 5: Next i`, or `With obj: End With`
    // are excluded outside strings and comments so Enter keeps the current indent level (#667).
    // Uses Unicode-aware identifier boundaries (`(?![\p{L}\p{M}\p{N}_])` with `/iu`) rather than
    // ASCII `\b` so non-ASCII identifiers like `case数 = 1` or `caseé = 1` never match (#667).
    increaseIndentPattern: new RegExp(
      '^[ \\t]*(?:(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*End[ \\t]+(?:Sub|Function)(?![\\p{L}\\p{M}\\p{N}_]))(?:(?:Public|Private|Friend|Global|Static)[ \\t]+)*(?:Sub|Function)[ \\t]+[\\p{L}_]' +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*End[ \\t]+Property(?![\\p{L}\\p{M}\\p{N}_]))(?:(?:Public|Private|Friend|Static)[ \\t]+)*Property[ \\t]+(?:Get|Let|Set)[ \\t]+[\\p{L}_]' +
        "|If[ \\t]+\\S.+(?<![\\p{L}\\p{M}\\p{N}_])Then[ \\t]*(?:'.*)?$" +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*Next(?![\\p{L}\\p{M}\\p{N}_]))(?:For[ \\t]+Each[ \\t]+[\\p{L}_][\\p{L}\\p{M}\\p{N}_]*[ \\t]+In[ \\t]+\\S.*' +
        "|For[ \\t]+[\\p{L}_][\\p{L}\\p{M}\\p{N}_]*[ \\t]*=.*(?<![\\p{L}\\p{M}\\p{N}_])To(?![\\p{L}\\p{M}\\p{N}_]).+)[ \\t]*(?:'.*)?$" +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*Loop(?![\\p{L}\\p{M}\\p{N}_]))Do(?:[ \\t]+(?:While|Until)[ \\t]+\\S.*)?[ \\t]*(?:\'.*)?$' +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*Wend(?![\\p{L}\\p{M}\\p{N}_]))While[ \\t]+\\S.*[ \\t]*(?:\'.*)?$' +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*End[ \\t]+With(?![\\p{L}\\p{M}\\p{N}_]))With[ \\t]+\\S.*[ \\t]*(?:\'.*)?$' +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*End[ \\t]+Select(?![\\p{L}\\p{M}\\p{N}_]))Select[ \\t]+Case[ \\t]+\\S.*[ \\t]*(?:\'.*)?$' +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*End[ \\t]+Select(?![\\p{L}\\p{M}\\p{N}_]))Case[ \\t]+\\S.*$' +
        "|Else(?:[ \\t]*'.*)?$" +
        "|ElseIf[ \\t]+\\S.+(?<![\\p{L}\\p{M}\\p{N}_])Then[ \\t]*(?:'.*)?$" +
        '|(?!(?:[^"\'\\r\\n]|"[^"\\r\\n]*")*:(?!=)[ \\t]*End[ \\t]+(?:Type|Enum)(?![\\p{L}\\p{M}\\p{N}_]))(?:(?:Public|Private|Global)[ \\t]+)*(?:Type|Enum)[ \\t]+[\\p{L}_]' +
        "|#[ \\t]*(?:If|ElseIf)[ \\t]+\\S.+(?<![\\p{L}\\p{M}\\p{N}_])Then[ \\t]*(?:'.*)?$" +
        "|#[ \\t]*Else(?:[ \\t]*'.*)?$)",
      // `u` so the \p{L} in the rules above is a letter rather than a literal 'p{L}', which
      // would match nothing and quietly stop the rule firing for every loop, ASCII included.
      "iu",
    ),
    // Closes a block. Else/ElseIf/Case pull their own line back; the on-enter rules indent the
    // lines that follow them again.
    // `EndIf` in one word closes a block If as `End If` does (MS-VBAL 5.4.2.8), and the VBE writes
    // it back as `End If`; the directive's `#EndIf` was already here and the block's was not
    // (upstream #88, 2026-09-23). `Case` and `ElseIf` require trailing horizontal whitespace so
    // typing identifier prefixes (`caseCount`, `case数`, `elseIfCount`) never triggers a stray
    // outdent, while single-word closers (`Next`, `Loop`, `Wend`, `Else`, `EndIf`) use Unicode
    // boundaries and are guarded structurally in `typing.ts` (#667).
    decreaseIndentPattern: new RegExp(
      "^[ \\t]*(?:End[ \\t]+(?:Sub|Function|Property|If|With|Select|Type|Enum)(?![\\p{L}\\p{M}\\p{N}_])" +
        "|EndIf(?![\\p{L}\\p{M}\\p{N}_])|#[ \\t]*End[ \\t]*If(?![\\p{L}\\p{M}\\p{N}_])" +
        "|#[ \\t]*Else(?:If)?(?![\\p{L}\\p{M}\\p{N}_])" +
        "|Next(?![\\p{L}\\p{M}\\p{N}_])|Loop(?![\\p{L}\\p{M}\\p{N}_])|Wend(?![\\p{L}\\p{M}\\p{N}_])" +
        "|Else(?![\\p{L}\\p{M}\\p{N}_])|ElseIf(?=[ \\t])|Case(?=[ \\t]))",
      "iu",
    ),
  },

  folding: {
    markers: {
      start: new RegExp(
        "^[ \\t]*(?:(?:Public|Private|Friend|Global|Static)[ \\t]+)*(?:Sub|Function)[ \\t]+[\\p{L}_]" +
          "|^[ \\t]*(?:(?:Public|Private|Friend|Static)[ \\t]+)*Property[ \\t]+(?:Get|Let|Set)[ \\t]+[\\p{L}_]" +
          "|^[ \\t]*(?:(?:Public|Private|Global)[ \\t]+)*(?:Type|Enum)[ \\t]+[\\p{L}_]",
        "iu",
      ),
      end: new RegExp(
        "^[ \\t]*End[ \\t]+(?:Sub|Function|Property|Type|Enum)(?![\\p{L}\\p{M}\\p{N}_])",
        "iu",
      ),
    },
  },

  onEnterRules: [
    {
      // Already on a continuation line (`previousLineText` ended with ` _`) and continuing again:
      // keep the current continuation indent instead of staircasing +1 level per line (#671).
      previousLineText: /[ \t]_[ \t]*$/,
      beforeText: /[ \t]_[ \t]*$/,
      action: { indentAction: monaco.languages.IndentAction.None },
    },
    {
      beforeText: /^[ \t]*If[ \t]+\S.+(?<![\p{L}\p{M}\p{N}_])Then[ \t]*(?:'.*)?$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText: /^[ \t]*Else(?:If[ \t]+\S.+(?<![\p{L}\p{M}\p{N}_])Then)?[ \t]*(?:'.*)?$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*End[ \t]+Select(?![\p{L}\p{M}\p{N}_]))Case[ \t]+\S.*$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*(?:(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*Next(?![\p{L}\p{M}\p{N}_]))(?:For[ \t]+Each[ \t]+[\p{L}_][\p{L}\p{M}\p{N}_]*[ \t]+In[ \t]+\S.*|For[ \t]+[\p{L}_][\p{L}\p{M}\p{N}_]*[ \t]*=.*(?<![\p{L}\p{M}\p{N}_])To(?![\p{L}\p{M}\p{N}_]).+)|(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*Loop(?![\p{L}\p{M}\p{N}_]))Do(?:[ \t]+(?:While|Until)[ \t]+\S.*)?|(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*Wend(?![\p{L}\p{M}\p{N}_]))While[ \t]+\S.*|(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*End[ \t]+With(?![\p{L}\p{M}\p{N}_]))With[ \t]+\S.*)[ \t]*(?:'.*)?$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*End[ \t]+Select(?![\p{L}\p{M}\p{N}_]))Select[ \t]+Case[ \t]+\S.*$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*End[ \t]+(?:Sub|Function)(?![\p{L}\p{M}\p{N}_]))(?:(?:Public|Private|Friend|Global|Static)[ \t]+)*(?:Sub|Function)[ \t]+[\p{L}_].*$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*End[ \t]+Property(?![\p{L}\p{M}\p{N}_]))(?:(?:Public|Private|Friend|Static)[ \t]+)*Property[ \t]+(?:Get|Let|Set)[ \t]+[\p{L}_].*$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*(?!(?:[^"'\r\n]|"[^"\r\n]*")*:(?!=)[ \t]*End[ \t]+(?:Type|Enum)(?![\p{L}\p{M}\p{N}_]))(?:(?:Public|Private|Global)[ \t]+)*(?:Type|Enum)[ \t]+[\p{L}_].*$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText:
        /^[ \t]*#[ \t]*(?:If|ElseIf)[ \t]+\S.+(?<![\p{L}\p{M}\p{N}_])Then[ \t]*(?:'.*)?$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
    {
      beforeText: /^[ \t]*#[ \t]*Else(?:[ \t]*'.*)?$/iu,
      action: { indentAction: monaco.languages.IndentAction.Indent },
    },
  ],
};

export function registerVba(): void {
  const known = monaco.languages.getLanguages().some((lang) => lang.id === VBA_LANGUAGE_ID);
  if (known) {
    return;
  }

  monaco.languages.register({
    id: VBA_LANGUAGE_ID,
    extensions: [".bas", ".cls", ".frm", ".vba"],
    aliases: ["VBA", "vba", "Visual Basic for Applications"],
  });
  installVbaMonarch([], []);
  monaco.languages.setLanguageConfiguration(VBA_LANGUAGE_ID, vbaLanguageConfiguration);
  monaco.languages.registerFoldingRangeProvider(VBA_LANGUAGE_ID, {
    provideFoldingRanges(model) {
      const lines = model.getLinesContent();
      return computeVbaFoldingRanges(lines).map((range) => ({
        start: range.start,
        end: range.end,
        ...(range.kind === "region"
          ? { kind: monaco.languages.FoldingRangeKind.Region }
          : range.kind === "comment"
            ? { kind: monaco.languages.FoldingRangeKind.Comment }
            : {}),
      }));
    },
  });
}
