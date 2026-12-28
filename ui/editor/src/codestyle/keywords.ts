/*
 * The VBA keyword table: reserved words, contextual keywords, and VBE canonical spellings.
 * Ported from pyPrettyVBA (src/pyprettyvba/keywords.py).
 */

import { asciiLower } from "./chars.js";

export const STATEMENT_KEYWORDS: readonly string[] = [
  "Call",
  "Case",
  "Close",
  "Const",
  "Declare",
  "DefBool",
  "DefByte",
  "DefCur",
  "DefDate",
  "DefDbl",
  "DefInt",
  "DefLng",
  "DefLngLng",
  "DefLngPtr",
  "DefObj",
  "DefSng",
  "DefStr",
  "DefVar",
  "Dim",
  "Do",
  "Else",
  "ElseIf",
  "End",
  "EndIf",
  "Enum",
  "Erase",
  "Event",
  "Exit",
  "For",
  "Friend",
  "Function",
  "Get",
  "Global",
  "GoSub",
  "GoTo",
  "If",
  "Implements",
  "Input",
  "Let",
  "Lock",
  "Loop",
  "LSet",
  "Next",
  "On",
  "Open",
  "Option",
  "Print",
  "Private",
  "Public",
  "Put",
  "RaiseEvent",
  "ReDim",
  "Resume",
  "Return",
  "RSet",
  "Seek",
  "Select",
  "Set",
  "Static",
  "Stop",
  "Sub",
  "Type",
  "Unlock",
  "Wend",
  "While",
  "With",
  "Write",
];

export const REM_KEYWORD = "Rem";

export const MARKER_KEYWORDS: readonly string[] = [
  "Any",
  "As",
  "ByRef",
  "ByVal",
  "Case",
  "Each",
  "Else",
  "In",
  "New",
  "Shared",
  "Until",
  "WithEvents",
  "Write",
  "Optional",
  "ParamArray",
  "Preserve",
  "Spc",
  "Tab",
  "Then",
  "To",
];

export const OPERATOR_IDENTIFIERS: readonly string[] = [
  "AddressOf",
  "And",
  "Eqv",
  "Imp",
  "Is",
  "Like",
  "New",
  "Mod",
  "Not",
  "Or",
  "TypeOf",
  "Xor",
];

export const RESERVED_NAMES: readonly string[] = [
  "Abs",
  "CBool",
  "CByte",
  "CCur",
  "CDate",
  "CDbl",
  "CDec",
  "CInt",
  "CLng",
  "CLngLng",
  "CLngPtr",
  "CSng",
  "CStr",
  "CVar",
  "CVErr",
  "Date",
  "Debug",
  "DoEvents",
  "Fix",
  "Int",
  "Len",
  "LenB",
  "Me",
  "PSet",
  "Scale",
  "Sgn",
  "String",
];

export const SPECIAL_FORMS: readonly string[] = [
  "Array",
  "Circle",
  "Input",
  "InputB",
  "LBound",
  "Scale",
  "UBound",
];

export const RESERVED_TYPE_IDENTIFIERS: readonly string[] = [
  "Boolean",
  "Byte",
  "Currency",
  "Date",
  "Double",
  "Integer",
  "Long",
  "LongLong",
  "LongPtr",
  "Single",
  "String",
  "Variant",
];

export const LITERAL_IDENTIFIERS: readonly string[] = ["True", "False", "Nothing", "Empty", "Null"];

export const FUTURE_RESERVED: readonly string[] = ["CDecl", "Decimal", "DefDec"];

export const RESERVED_FOR_IMPLEMENTATION_USE: readonly string[] = [
  "Attribute",
  "LINEINPUT",
  "VB_Base",
  "VB_Control",
  "VB_Creatable",
  "VB_Customizable",
  "VB_Description",
  "VB_Exposed",
  "VB_Ext_KEY",
  "VB_GlobalNameSpace",
  "VB_HelpID",
  "VB_Invoke_Func",
  "VB_Invoke_Property",
  "VB_Invoke_PropertyPut",
  "VB_Invoke_PropertyPutRef",
  "VB_MemberFlags",
  "VB_Name",
  "VB_PredeclaredId",
  "VB_ProcData",
  "VB_TemplateDerived",
  "VB_UserMemId",
  "VB_VarDescription",
  "VB_VarHelpID",
  "VB_VarMemberFlags",
  "VB_VarProcData",
  "VB_VarUserMemId",
];

export const CONTEXTUAL_KEYWORDS: ReadonlyMap<string, string> = new Map(
  [
    "Explicit",
    "Base",
    "Compare",
    "Binary",
    "Text",
    "Database",
    "Module",
    "PtrSafe",
    "Lib",
    "Alias",
    "Property",
    "Step",
    "Error",
    "Append",
    "Output",
    "Random",
    "Access",
    "Read",
    "Line",
    "Width",
    "Name",
    "Object",
  ].map((word) => [word.toLowerCase(), word]),
);

const CASED_LISTS: readonly (readonly string[])[] = [
  STATEMENT_KEYWORDS,
  [REM_KEYWORD],
  MARKER_KEYWORDS,
  OPERATOR_IDENTIFIERS,
  RESERVED_NAMES,
  SPECIAL_FORMS,
  RESERVED_TYPE_IDENTIFIERS,
  LITERAL_IDENTIFIERS,
  FUTURE_RESERVED,
];

export const CANONICAL: ReadonlyMap<string, string> = (() => {
  const table = new Map<string, string>();
  for (const words of CASED_LISTS) {
    for (const word of words) {
      const lower = word.toLowerCase();
      if (!table.has(lower)) {
        table.set(lower, word);
      }
    }
  }
  return table;
})();

export const RESERVED: ReadonlySet<string> = new Set([
  ...CANONICAL.keys(),
  ...RESERVED_FOR_IMPLEMENTATION_USE.map((w) => w.toLowerCase()),
]);

export const BINARY_OPERATOR_WORDS: ReadonlySet<string> = new Set([
  "and",
  "or",
  "xor",
  "eqv",
  "imp",
  "mod",
  "like",
  "is",
]);

export const UNARY_OPERATOR_WORDS: ReadonlySet<string> = new Set([
  "not",
  "addressof",
  "typeof",
  "new",
]);

export const OPERAND_WORDS: ReadonlySet<string> = new Set(
  [
    ...RESERVED_NAMES,
    ...SPECIAL_FORMS,
    ...RESERVED_TYPE_IDENTIFIERS,
    ...LITERAL_IDENTIFIERS,
    "Decimal",
  ].map((w) => w.toLowerCase()),
);

export const FUNCTION_WORDS: ReadonlySet<string> = new Set(
  [
    "Abs",
    "CBool",
    "CByte",
    "CCur",
    "CDate",
    "CDbl",
    "CDec",
    "CInt",
    "CLng",
    "CLngLng",
    "CLngPtr",
    "CSng",
    "CStr",
    "CVar",
    "CVErr",
    "Fix",
    "Int",
    "Len",
    "LenB",
    "Sgn",
    "Array",
    "Input",
    "InputB",
    "LBound",
    "UBound",
    "Date",
    "String",
    "Spc",
    "Tab",
    "DoEvents",
  ].map((w) => w.toLowerCase()),
);

export const DEFTYPE_KEYWORDS: ReadonlySet<string> = new Set(
  STATEMENT_KEYWORDS.filter((w) => w.startsWith("Def")).map((w) => w.toLowerCase()),
);

export function canonicalKeyword(word: string): string | null {
  return CANONICAL.get(asciiLower(word)) ?? null;
}

export function isReserved(word: string): boolean {
  return RESERVED.has(asciiLower(word));
}
