/*
 * Code snippets: a keyword the developer chooses, and the code it stands for (#256).
 *
 * Typing the keyword offers the snippet in the completion list, and accepting it puts the code
 * in. The list is the developer's own: nothing ships in it, and it is kept in the per-user
 * store beside the pane layout, so it is the same list in Excel, Word and Access.
 *
 * This file is the list and its rules, with no editor and no page in it, so it can be tested
 * by calling it. The dialog that edits the list is snippetsdialog.ts; the completion provider
 * that offers it is snippetcompletion.ts.
 */

import { uiT } from "./i18n.js";
import {
  parseJsonSafe,
  readUiPreference,
  watchUiPreference,
  writeUiPreference,
} from "./preferences.js";

export interface Snippet {
  /** What is typed to ask for it. A VBA name: letters, digits and underscores. */
  keyword: string;
  /** One line saying what it is, shown beside the keyword in the list. May be empty. */
  description: string;
  /** The code. `$1`, `$2` are places Tab moves to, `${1:text}` one with text in it, `$0` the end. */
  body: string;
}

/** The host refuses a stored value longer than 65,536 characters; this leaves room under it. */
export const MOST_STORED_CHARACTERS = 60000;

const KEYWORD = /^[\p{L}_][\p{L}\p{N}\p{M}_]*$/u;

/** The stored list as text. An object, because the store keeps objects. */
export function serialiseSnippets(snippets: readonly Snippet[]): string {
  return JSON.stringify({
    items: snippets.map(({ keyword, description, body }) => ({ keyword, description, body })),
  });
}

/**
 * The list a stored text holds. Anything that is not a snippet is left out, so a file edited
 * by hand, or written by a later version, costs the entries it got wrong and nothing else.
 */
export function parseSnippets(stored: string | null | undefined): Snippet[] {
  const parsed = parseJsonSafe<unknown>(stored, null);
  const items = (parsed as { items?: unknown } | null)?.items;
  if (!Array.isArray(items)) {
    return [];
  }

  const snippets: Snippet[] = [];
  const taken = new Set<string>();
  for (const item of items) {
    const { keyword, description, body } = (item ?? {}) as Record<string, unknown>;
    if (
      typeof keyword !== "string" ||
      typeof body !== "string" ||
      !KEYWORD.test(keyword) ||
      body.length === 0 ||
      taken.has(keyword.toLowerCase())
    ) {
      continue;
    }

    taken.add(keyword.toLowerCase());
    snippets.push({
      keyword,
      description: typeof description === "string" ? description : "",
      body: body.replace(/\r\n?/g, "\n"),
    });
  }

  return snippets;
}

/**
 * What is wrong with a snippet about to join the list, in words for the dialog, or null when
 * nothing is. `others` is the list without the one being edited. VBA does not tell `rst` from
 * `Rst`, so neither does a keyword.
 */
export function snippetProblem(snippet: Snippet, others: readonly Snippet[]): string | null {
  if (snippet.keyword.length === 0) {
    return "Give the snippet a keyword.";
  }
  if (!KEYWORD.test(snippet.keyword)) {
    return "A keyword starts with a letter and holds letters, digits and underscores.";
  }
  if (others.some((other) => other.keyword.toLowerCase() === snippet.keyword.toLowerCase())) {
    return `Another snippet already uses the keyword ${snippet.keyword}.`;
  }
  if (snippet.body.trim().length === 0) {
    return "Give the snippet some code.";
  }
  if (serialiseSnippets([...others, snippet]).length > MOST_STORED_CHARACTERS) {
    return "The snippets together are too long to save. Shorten one or remove one.";
  }
  return null;
}

/**
 * The word being typed at the end of `before`, when a snippet may be offered for it, else null.
 *
 * `before` is the line up to the caret. Nothing is offered inside a comment or a string, where
 * a keyword is only a word, or after a dot or a bang, where what follows is a member. An empty
 * word is answered as "": the list was asked for with nothing typed yet.
 */
export function snippetWordAt(before: string): string | null {
  let inString = false;
  for (let i = 0; i < before.length; i++) {
    const character = before[i];
    if (character === '"') {
      inString = !inString;
    } else if (character === "'" && !inString) {
      return null;
    }
  }

  if (inString || /^\s*Rem(\s|$)/i.test(before) || /:\s*Rem\s/i.test(before)) {
    return null;
  }

  const word = /[\p{L}_][\p{L}\p{N}\p{M}_]*$/u.exec(before)?.[0] ?? "";
  const lead = before.slice(0, before.length - word.length);
  if (/[.!]$/.test(lead) || /[\p{N}]$/u.test(lead)) {
    return null;
  }

  return word;
}

/**
 * Whether the word at the end of `before` is where a statement starts: the first thing on
 * the line, or the first after a `:`, a `Then` or an `Else`. That is where a block of code
 * goes. Anywhere else the caret is inside a statement - after `As`, after `=`, in a call's
 * arguments - and what the developer is reaching for there is a name.
 */
export function startsStatement(before: string): boolean {
  const word = /[\p{L}_][\p{L}\p{N}\p{M}_]*$/u.exec(before)?.[0] ?? "";
  const lead = before.slice(0, before.length - word.length);
  return /^\s*$/.test(lead) || /:\s*$/.test(lead) || /(^|\s)(Then|Else)\s+$/i.test(lead);
}

// ---- The list in use: read from the store, and told to whoever is listening. ----

let current: Snippet[] = parseSnippets(readStored());

function readStored(): string | null {
  try {
    return readUiPreference("snippets");
  } catch {
    return null;
  }
}

// The host's copy arrives after the page has started, and is the one that counts. It is
// written into this page's cache as it is adopted: once every key has been restored, the
// cache is sent back to the host whole, and a cache still holding what this WebView last saw
// would put that over a list another Office application has added to since.
watchUiPreference("snippets", (stored) => {
  writeUiPreference("snippets", stored);
  current = parseSnippets(stored);
});

/** The developer's snippets, in the order they keep them. */
export function snippets(): readonly Snippet[] {
  return current;
}

/** Curated built-in VBA productivity snippets offered alongside user-defined snippets. */
export const BUILTIN_VBA_SNIPPETS: readonly Snippet[] = [
  {
    keyword: "errhandler",
    description: "Standard On Error GoTo ErrHandler scaffold",
    body: [
      "On Error GoTo ErrHandler",
      "",
      "${1:' Body}",
      "",
      "CleanExit:",
      "    Exit ${2|Sub,Function|}",
      "",
      "ErrHandler:",
      '    Debug.Print "Error " & Err.Number & ": " & Err.Description',
      "    Resume CleanExit",
      "$0",
    ].join("\n"),
  },
  {
    keyword: "perfguard",
    description: "Excel performance guard (ScreenUpdating, Calculation, EnableEvents)",
    body: [
      "Dim prevUpdating As Boolean: prevUpdating = Application.ScreenUpdating",
      "Dim prevEvents As Boolean: prevEvents = Application.EnableEvents",
      "Dim prevCalc As XlCalculation: prevCalc = Application.Calculation",
      "On Error GoTo CleanExit",
      "Application.ScreenUpdating = False",
      "Application.EnableEvents = False",
      "Application.Calculation = xlCalculationManual",
      "",
      "${1:' Fast work here}",
      "",
      "CleanExit:",
      "    Application.Calculation = prevCalc",
      "    Application.EnableEvents = prevEvents",
      "    Application.ScreenUpdating = prevUpdating",
      "$0",
    ].join("\n"),
  },
  {
    keyword: "propgetlet",
    description: "Value property (Private field + Property Get/Let)",
    body: [
      "Private m${1:Name} As ${2:String}",
      "",
      "Public Property Get ${1:Name}() As ${2:String}",
      "    ${1:Name} = m${1:Name}",
      "End Property",
      "",
      "Public Property Let ${1:Name}(ByVal value As ${2:String})",
      "    m${1:Name} = value",
      "End Property$0",
    ].join("\n"),
  },
  {
    keyword: "propgetset",
    description: "Object property (Private field + Property Get/Set)",
    body: [
      "Private m${1:Item} As ${2:Object}",
      "",
      "Public Property Get ${1:Item}() As ${2:Object}",
      "    Set ${1:Item} = m${1:Item}",
      "End Property",
      "",
      "Public Property Set ${1:Item}(ByVal value As ${2:Object})",
      "    Set m${1:Item} = value",
      "End Property$0",
    ].join("\n"),
  },
  {
    keyword: "dict",
    description: "Late-bound Scripting.Dictionary loop",
    body: [
      "Dim ${1:dict} As Object",
      'Set ${1:dict} = CreateObject("Scripting.Dictionary")',
      "Dim ${2:key} As Variant",
      "For Each ${2:key} In ${1:dict}.Keys",
      "    ${3:Debug.Print ${2:key}, ${1:dict}(${2:key})}",
      "Next ${2:key}$0",
    ].join("\n"),
  },
  {
    keyword: "fso",
    description: "Late-bound Scripting.FileSystemObject scaffold",
    body: [
      "Dim ${1:fso} As Object",
      'Set ${1:fso} = CreateObject("Scripting.FileSystemObject")',
      "If ${1:fso}.FileExists(${2:filePath}) Then",
      "    $0",
      "End If",
    ].join("\n"),
  },
  {
    keyword: "adodb",
    description: "Late-bound ADODB Connection and Recordset query",
    body: [
      'Dim conn As Object: Set conn = CreateObject("ADODB.Connection")',
      'Dim rs As Object: Set rs = CreateObject("ADODB.Recordset")',
      "conn.Open ${1:connString}",
      "rs.Open ${2:sql}, conn",
      "Do While Not rs.EOF",
      "    ${3:' Process rs.Fields(0).Value}",
      "    rs.MoveNext",
      "Loop",
      "rs.Close: conn.Close$0",
    ].join("\n"),
  },
  {
    keyword: "lastrow",
    description: "Excel last non-empty row in a column",
    body: 'Dim ${1:lastRow} As Long\n${1:lastRow} = ${2:ws}.Cells(${2:ws}.Rows.Count, ${3:"A"}).End(xlUp).Row$0',
  },
];

let builtinsEnabled = readBuiltinFlag();

function readBuiltinFlag(): boolean {
  try {
    return readUiPreference("builtinSnippets") !== "false";
  } catch {
    return true;
  }
}

watchUiPreference("builtinSnippets", (stored) => {
  builtinsEnabled = stored !== "false";
});

/** Whether curated built-in VBA productivity snippets are offered in completion. */
export function builtinSnippetsEnabled(): boolean {
  return builtinsEnabled;
}

/** Enables or disables built-in VBA productivity snippets for this user. */
export function setBuiltinSnippetsEnabled(enabled: boolean): void {
  builtinsEnabled = enabled;
  writeUiPreference("builtinSnippets", enabled ? "true" : "false");
}

const BUILTIN_SNIPPET_DESC_KEYS: Readonly<Record<string, string>> = {
  errhandler: "ui.vbide.snippets.builtin.errhandler",
  perfguard: "ui.vbide.snippets.builtin.perfguard",
  propgetlet: "ui.vbide.snippets.builtin.propgetlet",
  propgetset: "ui.vbide.snippets.builtin.propgetset",
  dict: "ui.vbide.snippets.builtin.dict",
  fso: "ui.vbide.snippets.builtin.fso",
  adodb: "ui.vbide.snippets.builtin.adodb",
  lastrow: "ui.vbide.snippets.builtin.lastrow",
};

/**
 * Merges user snippets with built-in VBA snippets (when enabled). User snippets always take
 * precedence over any built-in snippet sharing the same keyword (case-insensitive).
 */
export function effectiveSnippets(
  userSnippets: readonly Snippet[] = current,
  includeBuiltins = builtinsEnabled,
): Snippet[] {
  if (!includeBuiltins) {
    return userSnippets.map((s) => ({ ...s }));
  }
  const seen = new Set(userSnippets.map((s) => s.keyword.toLowerCase()));
  const merged = userSnippets.map((s) => ({ ...s }));
  for (const builtin of BUILTIN_VBA_SNIPPETS) {
    if (!seen.has(builtin.keyword.toLowerCase())) {
      const descKey = BUILTIN_SNIPPET_DESC_KEYS[builtin.keyword];
      merged.push({
        ...builtin,
        description: descKey ? uiT(descKey) : builtin.description,
      });
    }
  }
  return merged;
}

/** Replaces the list and saves it for this user. */
export function saveSnippets(next: readonly Snippet[]): void {
  current = next.map((snippet) => ({ ...snippet }));
  writeUiPreference("snippets", serialiseSnippets(current));
}
