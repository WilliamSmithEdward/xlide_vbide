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

import { readUiPreference, watchUiPreference, writeUiPreference } from "./preferences.js";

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

const KEYWORD = /^[A-Za-z_][A-Za-z0-9_]*$/;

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
  if (!stored) {
    return [];
  }

  let parsed: unknown;
  try {
    parsed = JSON.parse(stored);
  } catch {
    return [];
  }

  const items = (parsed as { items?: unknown } | null)?.items;
  if (!Array.isArray(items)) {
    return [];
  }

  const snippets: Snippet[] = [];
  const taken = new Set<string>();
  for (const item of items) {
    const { keyword, description, body } = (item ?? {}) as Record<string, unknown>;
    if (typeof keyword !== "string" || typeof body !== "string"
      || !KEYWORD.test(keyword) || body.length === 0 || taken.has(keyword.toLowerCase())) {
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

  const word = /[A-Za-z_][A-Za-z0-9_]*$/.exec(before)?.[0] ?? "";
  const lead = before.slice(0, before.length - word.length);
  if (/[.!]$/.test(lead) || /[0-9]$/.test(lead)) {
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
  const word = /[A-Za-z_][A-Za-z0-9_]*$/.exec(before)?.[0] ?? "";
  const lead = before.slice(0, before.length - word.length);
  return /^\s*$/.test(lead) || /:\s*$/.test(lead) || /(^|\s)(Then|Else)\s+$/i.test(lead);
}

// ---- The list in use: read from the store, and told to whoever is listening. ----

let current: Snippet[] = parseSnippets(readStored());
const listeners = new Set<() => void>();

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
  listeners.forEach((listener) => listener());
});

/** The developer's snippets, in the order they keep them. */
export function snippets(): readonly Snippet[] {
  return current;
}

/** Replaces the list and saves it for this user. */
export function saveSnippets(next: readonly Snippet[]): void {
  current = next.map((snippet) => ({ ...snippet }));
  writeUiPreference("snippets", serialiseSnippets(current));
  listeners.forEach((listener) => listener());
}

/** Hears of every change to the list. Returns the way to stop listening. */
export function onSnippetsChanged(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}
