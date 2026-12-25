import { getActiveUiLanguage, uiT, uiTPlural, type XlideLanguage } from "../i18n.js";
import "../i18nCatalog.js";
import { RAW_M_CONSTANTS, RAW_M_FUNCTIONS, type RawMFunction } from "./mCatalogData";

/** Cloud database connectors supplementing the generated Excel M runtime catalog. */
const EXTRA_M_FUNCTIONS: readonly RawMFunction[] = [
  [
    "AmazonRedshift.Database",
    "Accessing data",
    "table",
    2,
    [
      ["server", "text", 0],
      ["database", "text", 0],
      ["options", "record", 3],
    ],
  ],
  [
    "Databricks.Catalogs",
    "Accessing data",
    "table",
    2,
    [
      ["host", "text", 0],
      ["httpPath", "text", 0],
      ["options", "record", 3],
    ],
  ],
  ["GoogleBigQuery.Database", "Accessing data", "table", 0, [["options", "record", 3]]],
  [
    "Snowflake.Databases",
    "Accessing data",
    "table",
    2,
    [
      ["server", "text", 0],
      ["warehouse", "text", 0],
      ["options", "record", 3],
    ],
  ],
];

export interface MParamInfo {
  readonly name: string;
  readonly type: string;
  readonly optional: boolean;
  readonly nullable: boolean;
  readonly enumNamespace?: string;
}

export interface MFunctionSymbol {
  readonly kind: "function";
  readonly name: string;
  readonly namespace: string;
  readonly member: string;
  readonly category: string;
  readonly returnType: string;
  readonly minArgs: number;
  readonly maxArgs: number;
  readonly params: readonly MParamInfo[];
  readonly signature: string;
  readonly summary: string;
}

export interface MConstantSymbol {
  readonly kind: "enum" | "type" | "const";
  readonly name: string;
  readonly namespace: string;
  readonly member: string;
  readonly value: string;
  readonly typeName: string;
  readonly summary: string;
}

export type MLibrarySymbol = MFunctionSymbol | MConstantSymbol;

export interface MIntrinsicInfo {
  readonly name: string;
  readonly signature: string;
  readonly summary: string;
  readonly insertText: string;
  readonly callable: boolean;
  readonly minArgs: number;
  readonly maxArgs: number;
}

export const M_KEYWORDS: readonly string[] = [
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
];

export const M_KEYWORD_SET: ReadonlySet<string> = new Set(M_KEYWORDS);

export const M_CONTEXTUAL_KEYWORDS: readonly string[] = ["catch", "nullable", "optional"];

export const M_PRIMITIVE_TYPES: readonly string[] = [
  "any",
  "anynonnull",
  "none",
  "null",
  "logical",
  "number",
  "time",
  "date",
  "datetime",
  "datetimezone",
  "duration",
  "text",
  "binary",
  "type",
  "list",
  "record",
  "table",
  "function",
  "action",
];

export const M_PRIMITIVE_TYPE_SET: ReadonlySet<string> = new Set(M_PRIMITIVE_TYPES);

export const M_INTRINSICS: readonly MIntrinsicInfo[] = [
  {
    name: "#date",
    signature: "#date(year as number, month as number, day as number) as date",
    summary: "Constructs a date value from year, month, and day numbers.",
    insertText: "#date(${1:2026}, ${2:1}, ${3:1})",
    callable: true,
    minArgs: 3,
    maxArgs: 3,
  },
  {
    name: "#time",
    signature: "#time(hour as number, minute as number, second as number) as time",
    summary: "Constructs a time value from hour, minute, and second numbers.",
    insertText: "#time(${1:0}, ${2:0}, ${3:0})",
    callable: true,
    minArgs: 3,
    maxArgs: 3,
  },
  {
    name: "#datetime",
    signature:
      "#datetime(year as number, month as number, day as number, hour as number, minute as number, second as number) as datetime",
    summary: "Constructs a datetime value from calendar and clock components.",
    insertText: "#datetime(${1:2026}, ${2:1}, ${3:1}, ${4:0}, ${5:0}, ${6:0})",
    callable: true,
    minArgs: 6,
    maxArgs: 6,
  },
  {
    name: "#datetimezone",
    signature:
      "#datetimezone(year as number, month as number, day as number, hour as number, minute as number, second as number, offsetHours as number, offsetMinutes as number) as datetimezone",
    summary: "Constructs a datetimezone value with a UTC hour/minute offset.",
    insertText: "#datetimezone(${1:2026}, ${2:1}, ${3:1}, ${4:0}, ${5:0}, ${6:0}, ${7:0}, ${8:0})",
    callable: true,
    minArgs: 8,
    maxArgs: 8,
  },
  {
    name: "#duration",
    signature:
      "#duration(days as number, hours as number, minutes as number, seconds as number) as duration",
    summary: "Constructs a duration value from days, hours, minutes, and seconds.",
    insertText: "#duration(${1:0}, ${2:0}, ${3:0}, ${4:0})",
    callable: true,
    minArgs: 4,
    maxArgs: 4,
  },
  {
    name: "#table",
    signature: "#table(columns as any, rows as list) as table",
    summary:
      "Constructs a table value from column names (or a table type) and a list of row lists.",
    insertText: '#table(${1:{"Col1", "Col2"}}, {${2:{"A", 1}}})',
    callable: true,
    minArgs: 2,
    maxArgs: 2,
  },
  {
    name: "#binary",
    signature: "#binary(data as any) as binary",
    summary: "Constructs a binary value from a Base64 string or list of byte numbers.",
    insertText: '#binary(${1:""})',
    callable: true,
    minArgs: 1,
    maxArgs: 1,
  },
  {
    name: "#infinity",
    signature: "#infinity as number",
    summary: "Positive floating-point infinity.",
    insertText: "#infinity",
    callable: false,
    minArgs: 0,
    maxArgs: 0,
  },
  {
    name: "#nan",
    signature: "#nan as number",
    summary: "Floating-point Not-a-Number (NaN).",
    insertText: "#nan",
    callable: false,
    minArgs: 0,
    maxArgs: 0,
  },
  {
    name: "#sections",
    signature: "#sections as record",
    summary: "Record of all sections in the current document environment.",
    insertText: "#sections",
    callable: false,
    minArgs: 0,
    maxArgs: 0,
  },
  {
    name: "#shared",
    signature: "#shared as record",
    summary:
      "Record of all shared library functions, types, constants, and workbook queries in scope.",
    insertText: "#shared",
    callable: false,
    minArgs: 0,
    maxArgs: 0,
  },
];

export const M_INTRINSIC_MAP: ReadonlyMap<string, MIntrinsicInfo> = new Map(
  M_INTRINSICS.map((item) => [item.name, item]),
);

/**
 * Explicit enum namespace overrides for standard library parameters whose runtime metadata
 * widens the type to `number`, `text`, or `any` instead of `Enum.Type`.
 */
const PARAM_ENUM_OVERRIDES: Readonly<Record<string, string>> = {
  "Csv.Document:extraValues": "ExtraValues",
  "Diagnostics.Trace:traceLevel": "TraceLevel",
  "Lines.FromBinary:quoteStyle": "QuoteStyle",
  "Lines.FromText:quoteStyle": "QuoteStyle",
  "Table.PositionOf:occurrence": "Occurrence",
  "Table.PositionOfAny:occurrence": "Occurrence",
  "Table.SplitColumn:extraColumns": "ExtraValues",
  "WebAction.Request:method": "WebMethod",
};

const NAMESPACE_DESCRIPTIONS: Readonly<Record<string, string>> = {
  Access: "Microsoft Access database connector functions.",
  ActiveDirectory: "Active Directory directory connector functions.",
  AdoDotNet: "ADO.NET data provider connector functions.",
  AnalysisServices: "SQL Server Analysis Services (SSAS) connector functions.",
  AzureStorage: "Azure Blob and Table Storage connector functions.",
  Binary: "Binary reading, conversion, compression, and inspection functions.",
  BinaryEncoding: "Binary text-encoding constants (Base64, Hex).",
  BinaryFormat: "Composable binary parser format constructors.",
  ByteOrder: "Byte-order constants for binary formats.",
  Character: "Single-character conversion functions.",
  Combiner: "Combiner functions for joining text lists into strings.",
  Comparer: "Value comparison functions (Ordinal, OrdinalIgnoreCase, FromCulture).",
  Compression: "Compression format constants (GZip, Deflate).",
  Csv: "CSV parsing and generation functions.",
  CsvStyle: "CSV quoting/newline handling constants.",
  Cube: "Multidimensional OLAP cube navigation and folding functions.",
  Date: "Date arithmetic, extraction, and formatting functions.",
  DateTime: "DateTime arithmetic, conversion, and extraction functions.",
  DateTimeZone: "Time-zone-aware DateTime functions.",
  Day: "Day-of-week enumeration constants.",
  Diagnostics: "Diagnostic tracing and logging helpers.",
  Duration: "Duration arithmetic and component extraction functions.",
  Error: "Structured M error record constructors.",
  Excel: "Excel workbook and current-workbook table/range connectors.",
  Exchange: "Microsoft Exchange data connector functions.",
  Expression: "M expression construction and dynamic evaluation functions.",
  ExtraValues: "Controls handling of extra fields or columns.",
  File: "Local file system read functions.",
  Folder: "Local folder enumeration functions.",
  Function: "Higher-order function inspection and invocation helpers.",
  GroupKind: "Controls local vs. global table grouping behavior.",
  Html: "HTML table extraction functions.",
  JoinAlgorithm: "Join algorithm hints for Table.Join and Table.NestedJoin.",
  JoinKind: "Join kind constants (Inner, LeftOuter, RightOuter, FullOuter, LeftAnti, RightAnti).",
  JoinSide: "Join side constants for fuzzy/merge operations.",
  Json: "JSON document parsing and serialization functions.",
  Lines: "Line-oriented text splitting and joining helpers.",
  List: "List creation, filtering, aggregation, sorting, and transformation functions.",
  Logical: "Boolean parsing and conversion functions.",
  MissingField: "Controls behavior when expected record or table fields are missing.",
  MySQL: "MySQL database connector functions.",
  Number: "Numeric arithmetic, rounding, trigonometry, bitwise, and formatting functions.",
  Occurrence: "Controls which match occurrence (First, Last, All) an operation targets.",
  OData: "OData feed connector functions.",
  Odbc: "ODBC data source connector functions.",
  OleDb: "OLE DB data source connector functions.",
  Oracle: "Oracle database connector functions.",
  Order: "Sort direction constants (Ascending, Descending).",
  Parquet: "Apache Parquet file reader functions.",
  Pdf: "PDF table and page extraction functions.",
  PostgreSQL: "PostgreSQL database connector functions.",
  Precision: "Numeric precision mode constants (Double, Decimal).",
  QuoteStyle: "Quoting behavior constants for CSV/delimited parsing.",
  RankKind: "Ranking tie-break constants for Table.AddRankColumn.",
  Record: "Record field lookup, transformation, renaming, and combination functions.",
  RelativePosition: "Relative index positioning constants (FromStart, FromEnd).",
  Replacer: "Value and text replacement helper functions.",
  RoundingMode: "Numeric rounding mode constants.",
  SapHana: "SAP HANA database connector functions.",
  SharePoint: "SharePoint lists, files, and tables connector functions.",
  Splitter: "Text splitting functions for delimiters, lengths, and transitions.",
  Sql: "SQL Server database connector functions.",
  Table: "Table creation, filtering, joins, grouping, pivoting, and transformation functions.",
  Text: "Text slicing, searching, trimming, splitting, padding, and formatting functions.",
  TextEncoding: "Character encoding code-page constants (Utf8, Utf16, Ascii, Windows).",
  Time: "Time arithmetic, extraction, and formatting functions.",
  TraceLevel: "Diagnostics trace severity constants.",
  Type: "M type inspection, facets, table/record/function type manipulation functions.",
  Uri: "URI building, escaping, and parsing functions.",
  Value: "Polymorphic value inspection, metadata, type conversion, and native query functions.",
  Web: "HTTP/HTTPS web content connector functions.",
  Xml: "XML document and table extraction functions.",
};

function formatParamText(p: MParamInfo): string {
  const opt = p.optional ? "optional " : "";
  const nul = p.nullable && p.type !== "any" && p.type !== "null" ? "nullable " : "";
  const typeLabel = p.enumNamespace ? `${p.enumNamespace}.Type` : p.type;
  return `${opt}${p.name} as ${nul}${typeLabel}`;
}

function splitName(full: string): { namespace: string; member: string } {
  const dot = full.indexOf(".");
  if (dot < 0) return { namespace: "", member: full };
  return { namespace: full.slice(0, dot), member: full.slice(dot + 1) };
}

function summarizeFunction(
  name: string,
  category: string,
  ret: string,
  params: readonly MParamInfo[],
): string {
  const { namespace } = splitName(name);
  const nsNote = NAMESPACE_DESCRIPTIONS[namespace];
  const catText = category ? uiT("ui.vbide.pq.catalog.category", { category }) : (nsNote ?? "");
  const argCount =
    params.length === 0
      ? uiT("ui.vbide.pq.catalog.takesNoArgs")
      : uiTPlural(
          "ui.vbide.pq.catalog.takesParamsOne",
          "ui.vbide.pq.catalog.takesParamsMany",
          params.length,
        );
  return catText
    ? uiT("ui.vbide.pq.catalog.returnsWithNote", { args: argCount, returnType: ret, note: catText })
    : uiT("ui.vbide.pq.catalog.returns", { args: argCount, returnType: ret });
}

function summarizeConstant(
  _name: string,
  kind: "enum" | "type" | "const",
  value: string,
  typeName: string,
): string {
  if (kind === "enum") {
    return uiT("ui.vbide.pq.catalog.enumValue", { typeName, value });
  }
  if (kind === "type") {
    return uiT("ui.vbide.pq.catalog.typeFacet", { value });
  }
  return uiT("ui.vbide.pq.catalog.stdConst", { typeName, value });
}

export interface MLibraryCatalog {
  readonly functions: readonly MFunctionSymbol[];
  readonly constants: readonly MConstantSymbol[];
  readonly all: readonly MLibrarySymbol[];
  readonly byName: ReadonlyMap<string, MLibrarySymbol>;
  readonly byLowerName: ReadonlyMap<string, string>;
  readonly namespaces: readonly string[];
  readonly byNamespace: ReadonlyMap<string, readonly MLibrarySymbol[]>;
  readonly enumsByNamespace: ReadonlyMap<string, readonly MConstantSymbol[]>;
  readonly namespaceDescription: (ns: string) => string;
}

let cachedCatalog: MLibraryCatalog | null = null;
let cachedCatalogLanguage: XlideLanguage | null = null;

export function getMLibraryCatalog(): MLibraryCatalog {
  const activeLang = getActiveUiLanguage();
  if (cachedCatalog && cachedCatalogLanguage === activeLang) return cachedCatalog;
  cachedCatalogLanguage = activeLang;

  const functions: MFunctionSymbol[] = [];
  const constants: MConstantSymbol[] = [];
  const byName = new Map<string, MLibrarySymbol>();
  const byLowerName = new Map<string, string>();
  const byNamespace = new Map<string, MLibrarySymbol[]>();
  const enumsByNamespace = new Map<string, MConstantSymbol[]>();

  // Register constants first so enum namespaces are known when inferring missing enumNamespace links on functions.
  for (const raw of RAW_M_CONSTANTS) {
    const [name, kind, value, typeName] = raw;
    const { namespace, member } = splitName(name);
    const sym: MConstantSymbol = {
      kind,
      name,
      namespace,
      member,
      value,
      typeName,
      summary: summarizeConstant(name, kind, value, typeName),
    };
    constants.push(sym);
    byName.set(name, sym);
    byLowerName.set(name.toLowerCase(), name);
    if (namespace) {
      let list = byNamespace.get(namespace);
      if (!list) {
        list = [];
        byNamespace.set(namespace, list);
      }
      list.push(sym);
      if (kind === "enum") {
        let eList = enumsByNamespace.get(namespace);
        if (!eList) {
          eList = [];
          enumsByNamespace.set(namespace, eList);
        }
        eList.push(sym);
      }
    }
  }

  for (const raw of [...RAW_M_FUNCTIONS, ...EXTRA_M_FUNCTIONS]) {
    const [name, category, returnType, minArgs, rawParams] = raw;
    if (byName.has(name)) continue;
    const { namespace, member } = splitName(name);
    const params: MParamInfo[] = rawParams.map((rp) => {
      const base: MParamInfo = {
        name: rp[0],
        type: rp[1],
        optional: (rp[2] & 1) !== 0,
        nullable: (rp[2] & 2) !== 0,
      };
      let enumNs = rp[3] ?? PARAM_ENUM_OVERRIDES[`${name}:${rp[0]}`];
      if (!enumNs && rp[1].endsWith(".Type")) {
        const candidateNs = rp[1].slice(0, -".Type".length);
        if (enumsByNamespace.has(candidateNs)) {
          enumNs = candidateNs;
        }
      }
      return enumNs ? { ...base, enumNamespace: enumNs } : base;
    });
    const signature = `${name}(${params.map(formatParamText).join(", ")}) as ${returnType}`;
    const sym: MFunctionSymbol = {
      kind: "function",
      name,
      namespace,
      member,
      category,
      returnType,
      minArgs,
      maxArgs: params.length,
      params,
      signature,
      summary: summarizeFunction(name, category, returnType, params),
    };
    functions.push(sym);
    byName.set(name, sym);
    byLowerName.set(name.toLowerCase(), name);
    if (namespace) {
      let list = byNamespace.get(namespace);
      if (!list) {
        list = [];
        byNamespace.set(namespace, list);
      }
      list.push(sym);
    }
  }

  const all: MLibrarySymbol[] = [...functions, ...constants];
  const namespaces = Array.from(byNamespace.keys()).sort();

  cachedCatalog = {
    functions,
    constants,
    all,
    byName,
    byLowerName,
    namespaces,
    byNamespace,
    enumsByNamespace,
    namespaceDescription: (ns: string) =>
      NAMESPACE_DESCRIPTIONS[ns] ?? `Power Query M ${ns} namespace.`,
  };
  return cachedCatalog;
}

/** Escapes raw text for placement inside a Power Query M `"..."` string literal or `#"..."` identifier. */
export function escapeMStringLiteral(raw: string): string {
  return raw
    .replace(/#\(/g, "#(#)(")
    .replace(/"/g, '""')
    .replace(/\r/g, "#(cr)")
    .replace(/\n/g, "#(lf)")
    .replace(/\t/g, "#(tab)");
}

function levenshteinBounded(a: string, b: string): number {
  const m = a.length;
  const n = b.length;
  if (Math.abs(m - n) > 3) return 99;
  const dp: number[] = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    let prev = dp[0]!;
    dp[0] = i;
    for (let j = 1; j <= n; j++) {
      const tmp = dp[j]!;
      const cost = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
      dp[j] = Math.min(dp[j]! + 1, dp[j - 1]! + 1, prev + cost);
      prev = tmp;
    }
  }
  return dp[n]!;
}

/** Suggests the closest standard-library `Namespace.Member` symbol (within Levenshtein distance < 3), or `undefined`. */
export function suggestMStdLibMember(namespace: string, member: string): string | undefined {
  if (!namespace || !member) return undefined;
  const catalog = getMLibraryCatalog();
  const list = catalog.byNamespace.get(namespace);
  if (!list || list.length === 0) return undefined;
  const targetLower = member.toLowerCase();
  let best: string | undefined;
  let bestDist = 3;
  for (const sym of list) {
    if (sym.member === member) continue;
    const d = levenshteinBounded(targetLower, sym.member.toLowerCase());
    if (d < bestDist) {
      bestDist = d;
      best = sym.name;
    }
  }
  return best;
}

/** Formats an identifier for M source, wrapping in #"..." when required. */
export function formatMIdentifier(name: string): string {
  const quote = (): string => `#"${escapeMStringLiteral(name)}"`;
  if (name.length === 0 || M_KEYWORD_SET.has(name)) {
    return quote();
  }
  const segments = name.split(".");
  for (const seg of segments) {
    if (seg.length === 0 || M_KEYWORD_SET.has(seg) || !/^[\p{L}_][\p{L}\p{N}_]*$/u.test(seg)) {
      return quote();
    }
  }
  return name;
}

/**
 * Formats a column/field name for insertion inside an M bracket selector `[...]`.
 * Simple alphanumeric/space names remain bare (`[Total Sales]`), while names containing
 * punctuation, dots, quotes, control chars, or M keywords are quoted (`[#"Total (USD)"]`).
 */
export function formatMFieldSelector(name: string): string {
  if (name.length === 0) return '#""';
  const trimmed = name.trim();
  if (trimmed === name && !/\s{2,}/.test(name) && !M_KEYWORD_SET.has(name)) {
    const words = name.split(" ");
    if (
      words.every((w) => /^[\p{L}\p{N}_]+$/u.test(w)) &&
      !words.some((w) => M_KEYWORD_SET.has(w))
    ) {
      return name;
    }
  }
  return formatMIdentifier(name);
}

/** Decodes Power Query M `#(...)` escape sequences inside quoted identifiers and string literals. */
export function decodeMEscapes(inner: string): string {
  const unescapedQuotes = inner.replace(/""/g, '"');
  if (!unescapedQuotes.includes("#(")) return unescapedQuotes;
  return unescapedQuotes.replace(/#\(([^)]*)\)/g, (match, body: string) => {
    const parts = body.split(",");
    let out = "";
    for (const rawPart of parts) {
      const p = rawPart.trim();
      if (p === "#") {
        out += "#";
      } else if (p === "cr") {
        out += "\r";
      } else if (p === "lf") {
        out += "\n";
      } else if (p === "tab") {
        out += "\t";
      } else if (/^[0-9A-Fa-f]{4}$/.test(p) || /^[0-9A-Fa-f]{8}$/.test(p)) {
        const cp = parseInt(p, 16);
        if (cp >= 0 && cp <= 0x10ffff) {
          out += String.fromCodePoint(cp);
        } else {
          return match;
        }
      } else {
        return match;
      }
    }
    return out;
  });
}

/** Unquotes a #"..." M identifier to its logical name, or returns regular identifiers unchanged. */
export function unquoteMIdentifier(raw: string): string {
  if (raw.length >= 3 && raw.startsWith('#"') && raw.endsWith('"')) {
    return decodeMEscapes(raw.slice(2, -1));
  }
  return raw;
}
