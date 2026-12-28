/*
 * Built-in VBA and Office host library name tables for identifier-case.
 * Hydrates the full compact table from ./codestyle-names.json.gz on startup (zero bundle bloat)
 * while providing a built-in core fallback for immediate synchronous formatting.
 */

export const HOSTS = ["excel", "word", "powerpoint", "access"] as const;
export type HostLibrary = (typeof HOSTS)[number];

export interface CompactNamesTable {
  readonly source?: Record<string, string>;
  readonly vba: readonly string[];
  readonly compiler: readonly string[];
  readonly members: Readonly<Record<string, readonly string[]>>;
  readonly hosts: Readonly<Record<string, readonly string[]>>;
  readonly library: Readonly<Record<string, readonly string[]>>;
  readonly ambig: Readonly<Record<string, readonly string[]>>;
}

const CORE_FALLBACK_TABLE: CompactNamesTable = {
  vba: [
    "AppActivate",
    "Asc",
    "AscB",
    "AscW",
    "Atn",
    "Beep",
    "CallByName",
    "ChDir",
    "ChDrive",
    "Choose",
    "Chr",
    "Chr$",
    "ChrB",
    "ChrB$",
    "ChrW",
    "ChrW$",
    "Collection",
    "Command",
    "Command$",
    "Cos",
    "CreateObject",
    "CurDir",
    "CurDir$",
    "DateAdd",
    "DateDiff",
    "DatePart",
    "DateSerial",
    "DateValue",
    "Day",
    "DDB",
    "Dir",
    "Dir$",
    "Environ",
    "Environ$",
    "EOF",
    "Err",
    "ErrObject",
    "Error",
    "Error$",
    "Exp",
    "FileAttr",
    "FileCopy",
    "FileDateTime",
    "FileLen",
    "Filter",
    "Format",
    "Format$",
    "FormatCurrency",
    "FormatDateTime",
    "FormatNumber",
    "FormatPercent",
    "FreeFile",
    "FV",
    "GetAllSettings",
    "GetAttr",
    "GetObject",
    "GetSetting",
    "Hex",
    "Hex$",
    "Hour",
    "IIf",
    "InputBox",
    "InStr",
    "InStrB",
    "InStrRev",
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
    "Kill",
    "LCase",
    "LCase$",
    "Left",
    "Left$",
    "LeftB",
    "LeftB$",
    "Loc",
    "LOF",
    "Log",
    "LTrim",
    "LTrim$",
    "Mid",
    "Mid$",
    "MidB",
    "MidB$",
    "Minute",
    "MIRR",
    "MkDir",
    "Month",
    "MonthName",
    "MsgBox",
    "Now",
    "NPer",
    "NPV",
    "Oct",
    "Oct$",
    "Partition",
    "Pmt",
    "PPmt",
    "PV",
    "QBColor",
    "Randomize",
    "Rate",
    "Replace",
    "RGB",
    "Right",
    "Right$",
    "RightB",
    "RightB$",
    "RmDir",
    "Rnd",
    "Round",
    "RTrim",
    "RTrim$",
    "SaveSetting",
    "Second",
    "SendKeys",
    "SetAttr",
    "Shell",
    "Sin",
    "SLN",
    "Space",
    "Space$",
    "Split",
    "Sqr",
    "Str",
    "Str$",
    "StrComp",
    "StrConv",
    "StrReverse",
    "Switch",
    "SYD",
    "Tan",
    "Time",
    "Time$",
    "Timer",
    "TimeSerial",
    "TimeValue",
    "Trim",
    "Trim$",
    "TypeName",
    "UCase",
    "UCase$",
    "Val",
    "VarType",
    "VBA",
    "vbAbort",
    "vbAbortRetryIgnore",
    "vbApplicationModal",
    "vbArray",
    "vbBack",
    "vbBinaryCompare",
    "vbBoolean",
    "vbByte",
    "vbCancel",
    "vbCr",
    "vbCritical",
    "vbCrLf",
    "vbCurrency",
    "vbDataObject",
    "vbDate",
    "vbDecimal",
    "vbDefaultButton1",
    "vbDefaultButton2",
    "vbDefaultButton3",
    "vbDirectory",
    "vbDouble",
    "vbEmpty",
    "vbError",
    "vbExclamation",
    "vbFalse",
    "vbFormFeed",
    "vbFriday",
    "vbHidden",
    "vbIgnore",
    "vbInformation",
    "vbInteger",
    "vbLf",
    "vbLong",
    "vbLongLong",
    "vbMonday",
    "vbNewLine",
    "vbNo",
    "vbNormal",
    "vbNull",
    "vbNullChar",
    "vbNullString",
    "vbObject",
    "vbObjectError",
    "vbOK",
    "vbOKCancel",
    "vbOKOnly",
    "vbQuestion",
    "vbReadOnly",
    "vbRetry",
    "vbRetryCancel",
    "vbSaturday",
    "vbSingle",
    "vbString",
    "vbSunday",
    "vbSystem",
    "vbSystemModal",
    "vbTab",
    "vbTextCompare",
    "vbThursday",
    "vbTrue",
    "vbTuesday",
    "vbUseDefault",
    "vbVariant",
    "vbVerticalTab",
    "vbVolume",
    "vbWednesday",
    "vbYes",
    "vbYesNo",
    "vbYesNoCancel",
    "Weekday",
    "WeekdayName",
    "Year",
  ],
  compiler: ["VBA6", "VBA7", "Win16", "Win32", "Win64", "Mac"],
  members: {
    debug: ["Assert", "Print"],
    err: [
      "Clear",
      "Description",
      "HelpContext",
      "HelpFile",
      "LastDllError",
      "Number",
      "Raise",
      "Source",
    ],
  },
  hosts: {
    excel: [
      "ActiveCell",
      "ActiveChart",
      "ActiveSheet",
      "ActiveWindow",
      "ActiveWorkbook",
      "Application",
      "Cells",
      "Chart",
      "Charts",
      "Columns",
      "Excel",
      "ListObject",
      "ListObjects",
      "Name",
      "Names",
      "PivotTable",
      "Range",
      "Rows",
      "Selection",
      "Sheets",
      "ThisWorkbook",
      "Window",
      "Windows",
      "Workbook",
      "Workbooks",
      "Worksheet",
      "WorksheetFunction",
      "Worksheets",
      "xlCalculationAutomatic",
      "xlCalculationManual",
      "xlConstants",
      "xlDown",
      "xlFormulas",
      "xlLeft",
      "xlNone",
      "xlPasteValues",
      "xlRight",
      "xlToLeft",
      "xlToRight",
      "xlUp",
      "xlValues",
      "xlWhole",
      "xlYes",
    ],
    word: [
      "ActiveDocument",
      "Application",
      "Document",
      "Documents",
      "Paragraph",
      "Range",
      "Selection",
      "ThisDocument",
      "Word",
    ],
    powerpoint: [
      "ActivePresentation",
      "Application",
      "PowerPoint",
      "Presentation",
      "Presentations",
      "Shape",
      "Slide",
      "Slides",
    ],
    access: [
      "Access",
      "Application",
      "CurrentDb",
      "CurrentProject",
      "DoCmd",
      "Form",
      "Forms",
      "Report",
      "Reports",
      "Screen",
    ],
  },
  library: {
    vba: [],
    excel: [
      "Activate",
      "Address",
      "Calculation",
      "ClearContents",
      "Close",
      "Column",
      "Copy",
      "Count",
      "DisplayAlerts",
      "EnableEvents",
      "End",
      "EntireColumn",
      "EntireRow",
      "Find",
      "Font",
      "Formula",
      "Formula2",
      "Interior",
      "Item",
      "Offset",
      "PasteSpecial",
      "Resize",
      "Row",
      "Save",
      "ScreenUpdating",
      "Select",
      "Text",
      "UsedRange",
      "Value",
      "Value2",
      "Visible",
    ],
    word: ["Content", "Paragraphs", "Save", "Text"],
    powerpoint: ["Shapes", "Slides", "TextFrame"],
    access: ["OpenForm", "OpenQuery", "OpenReport", "RunSQL"],
  },
  ambig: {},
};

let activeTable: CompactNamesTable = CORE_FALLBACK_TABLE;
let fullTableLoaded = false;
let loadPromise: Promise<boolean> | null = null;

const builtinCache = new Map<string, ReadonlyMap<string, string>>();
const libraryCache = new Map<string, ReadonlyMap<string, string>>();
const memberCache = new Map<string, ReadonlyMap<string, string>>();

function clearCaches(): void {
  builtinCache.clear();
  libraryCache.clear();
  memberCache.clear();
}

export function isFullNamesTableLoaded(): boolean {
  return fullTableLoaded;
}

/** Hydrates the built-in & host library tables from a parsed CompactNamesTable object. */
export function setCodeStyleNamesTable(table: CompactNamesTable): void {
  activeTable = table;
  fullTableLoaded = true;
  clearCaches();
}

/** Decompresses gzip bytes using the standard Web Streams API (Chromium/WebView2/Node 18+). */
export async function loadCodeStyleNamesFromGzipBytes(bytes: Uint8Array): Promise<boolean> {
  if (typeof DecompressionStream !== "function") {
    return false;
  }
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const stream = new Blob([copy]).stream().pipeThrough(new DecompressionStream("gzip"));
  const text = await new Response(stream).text();
  const parsed = JSON.parse(text) as CompactNamesTable;
  if (parsed && Array.isArray(parsed.vba) && parsed.hosts && parsed.library) {
    setCodeStyleNamesTable(parsed);
    return true;
  }
  return false;
}

/**
 * Loads `./codestyle-names.json.gz` once in browser/WebView2 contexts.
 * Safe to call repeatedly; resolves `true` when hydrated, `false` when unavailable.
 */
export function ensureCodeStyleNamesLoaded(url = "./codestyle-names.json.gz"): Promise<boolean> {
  if (fullTableLoaded) return Promise.resolve(true);
  if (loadPromise) return loadPromise;
  if (typeof fetch !== "function" || typeof DecompressionStream !== "function") {
    return Promise.resolve(false);
  }
  loadPromise = (async () => {
    try {
      const response = await fetch(url);
      if (!response.ok) return false;
      if (response.body) {
        const text = await new Response(
          response.body.pipeThrough(new DecompressionStream("gzip")),
        ).text();
        const parsed = JSON.parse(text) as CompactNamesTable;
        if (parsed && Array.isArray(parsed.vba) && parsed.hosts && parsed.library) {
          setCodeStyleNamesTable(parsed);
          return true;
        }
        return false;
      }
      const buf = new Uint8Array(await response.arrayBuffer());
      return await loadCodeStyleNamesFromGzipBytes(buf);
    } catch {
      return false;
    } finally {
      if (!fullTableLoaded) {
        loadPromise = null;
      }
    }
  })();
  return loadPromise;
}

export function builtinNames(hosts: readonly string[]): ReadonlyMap<string, string> {
  const key = [...hosts].sort().join(",");
  const cached = builtinCache.get(key);
  if (cached) return cached;
  const names = new Map<string, string>();
  const sources: (readonly string[])[] = [activeTable.vba, activeTable.compiler];
  for (const host of hosts) {
    const list = activeTable.hosts[host];
    if (list) sources.push(list);
  }
  for (const source of sources) {
    for (const name of source) {
      const lower = name.toLowerCase();
      if (!names.has(lower)) names.set(lower, name);
    }
  }
  builtinCache.set(key, names);
  return names;
}

export function libraryNames(hosts: readonly string[]): ReadonlyMap<string, string> {
  const key = [...hosts].sort().join(",");
  const cached = libraryCache.get(key);
  if (cached) return cached;
  const names = new Map<string, string>();

  const applyLibraryBucket = (bucket: string): void => {
    const vals = activeTable.library[bucket];
    if (vals) {
      for (const spelling of vals) {
        const lk = spelling.toLowerCase();
        if (!names.has(lk)) names.set(lk, spelling);
      }
    }
    const amb = activeTable.ambig[bucket];
    if (amb) {
      for (const lk of amb) {
        if (!names.has(lk)) names.set(lk, "");
      }
    }
  };

  if (activeTable.library.vba && activeTable.library.vba.length > 0) {
    applyLibraryBucket("vba");
  } else {
    // Fallback mode when full table is not yet loaded: seed from core vba + members.
    for (const name of activeTable.vba) {
      const lk = name.toLowerCase();
      if (!names.has(lk)) names.set(lk, name);
    }
    for (const list of Object.values(activeTable.members)) {
      for (const name of list) {
        const lk = name.toLowerCase();
        if (!names.has(lk)) names.set(lk, name);
      }
    }
  }
  for (const c of activeTable.compiler) {
    const lk = c.toLowerCase();
    if (!names.has(lk)) names.set(lk, c);
  }
  for (const host of hosts) {
    if (!fullTableLoaded) {
      const globals = activeTable.hosts[host];
      if (globals) {
        for (const name of globals) {
          const lk = name.toLowerCase();
          if (!names.has(lk)) names.set(lk, name);
        }
      }
    }
    applyLibraryBucket(host);
  }
  libraryCache.set(key, names);
  return names;
}

export function memberNames(objectName: string): ReadonlyMap<string, string> {
  const lower = objectName.toLowerCase();
  const cached = memberCache.get(lower);
  if (cached) return cached;
  let result: Map<string, string>;
  if (lower === "vba") {
    result = new Map(builtinNames([]));
  } else if ((HOSTS as readonly string[]).includes(lower)) {
    result = new Map();
    for (const name of activeTable.hosts[lower] ?? []) {
      result.set(name.toLowerCase(), name);
    }
  } else {
    result = new Map();
    for (const name of activeTable.members[lower] ?? []) {
      result.set(name.toLowerCase(), name);
    }
  }
  memberCache.set(lower, result);
  return result;
}
