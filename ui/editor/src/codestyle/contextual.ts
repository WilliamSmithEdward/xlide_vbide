/*
 * Contextual keywords: ordinary identifiers that the VBE capitalizes only inside the
 * statement that gives them meaning (`Option Explicit`, `Declare PtrSafe Lib Alias`,
 * `For ... Step`, `On Error`, etc.).
 * Ported from pyPrettyVBA (src/pyprettyvba/contextual.py).
 */

import { Document, LineKind, StatementKind, type Statement } from "./document.js";
import { CONTEXTUAL_KEYWORDS } from "./keywords.js";
import { isWordToken, TokenKind } from "./lexer.js";

const OPTION_WORDS = new Set(["explicit", "base", "compare", "binary", "text", "database", "module"]);
const OPEN_WORDS = new Set(["append", "binary", "output", "random", "access", "read"]);

const contextualCache = new WeakMap<Document, Map<number, string>>();

export function contextualKeywords(doc: Document): Map<number, string> {
  const cached = contextualCache.get(doc);
  if (cached) return cached;
  const found = new Map<number, string>();
  for (const line of doc.lines) {
    if (line.kind !== LineKind.CODE) continue;
    for (const statement of line.statements) {
      collectStatementContextual(doc, statement, found);
    }
  }
  contextualCache.set(doc, found);
  return found;
}

function collectStatementContextual(
  doc: Document,
  statement: Statement,
  found: Map<number, string>,
): void {
  const tokens = doc.tokens;
  const indices = statement.tokens;
  if (indices.length === 0) return;

  const mark = (j: number): void => {
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.IDENTIFIER) {
      const spelling = CONTEXTUAL_KEYWORDS.get(tok.lower);
      if (spelling !== undefined) {
        found.set(j, spelling);
      }
    }
  };

  const word = (k: number): string => {
    if (k >= 0 && k < indices.length && isWordToken(tokens[indices[k]!]!)) {
      return tokens[indices[k]!]!.lower;
    }
    return "";
  };

  // `As Object` / `New Object` anywhere: Object is a type name, not a reserved word.
  for (let k = 1; k < indices.length; k++) {
    const curr = tokens[indices[k]!]!;
    const prev = tokens[indices[k - 1]!]!;
    if (curr.lower === "object" && (prev.lower === "as" || prev.lower === "new")) {
      mark(indices[k]!);
    }
  }

  const kind = statement.kind;
  const first = word(0);
  if (kind === StatementKind.OPTION) {
    for (let k = 1; k < indices.length; k++) {
      const j = indices[k]!;
      if (OPTION_WORDS.has(tokens[j]!.lower)) {
        mark(j);
      }
    }
    return;
  }
  if (kind === StatementKind.DECLARE) {
    for (const j of indices) {
      const tok = tokens[j]!;
      if (tok.kind === TokenKind.PUNCTUATION && tok.text === "(") break;
      if (tok.lower === "ptrsafe" || tok.lower === "lib" || tok.lower === "alias") {
        mark(j);
      }
    }
    return;
  }
  if (kind === StatementKind.PROC_START || kind === StatementKind.PROC_END) {
    for (const j of indices) {
      if (tokens[j]!.lower === "property") {
        mark(j);
        break;
      }
    }
    return;
  }
  if (kind === StatementKind.FOR) {
    let depth = 0;
    let seenTo = false;
    for (let k = 1; k < indices.length; k++) {
      const j = indices[k]!;
      const tok = tokens[j]!;
      if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
        depth += tok.text === "(" ? 1 : -1;
      } else if (depth === 0) {
        if (!seenTo && tok.kind === TokenKind.KEYWORD && tok.lower === "to") {
          seenTo = true;
        } else if (seenTo && tok.lower === "step" && !doc.isMemberName(j)) {
          mark(j);
          break;
        }
      }
    }
    return;
  }
  if (kind === StatementKind.DEFTYPE) return;

  if (first === "exit" && word(1) === "property") {
    mark(indices[1]!);
  } else if (first === "on" && word(1) === "error") {
    mark(indices[1]!);
  } else if (
    first === "error" &&
    indices.length > 1 &&
    tokens[indices[1]!]!.kind !== TokenKind.PUNCTUATION
  ) {
    mark(indices[0]!);
  } else if (first === "open") {
    for (let k = 1; k < indices.length; k++) {
      const j = indices[k]!;
      if (OPEN_WORDS.has(tokens[j]!.lower)) {
        mark(j);
      }
    }
  } else if (first === "line" && word(1) === "input") {
    mark(indices[0]!);
  } else if (first === "width" && indices.length > 1 && tokens[indices[1]!]!.text === "#") {
    mark(indices[0]!);
  } else if (
    first === "name" &&
    indices.length > 1 &&
    (tokens[indices[1]!]!.kind === TokenKind.IDENTIFIER ||
      tokens[indices[1]!]!.kind === TokenKind.STRING ||
      tokens[indices[1]!]!.kind === TokenKind.KEYWORD)
  ) {
    for (let k = 2; k < indices.length; k++) {
      if (tokens[indices[k]!]!.lower === "as") {
        mark(indices[0]!);
        break;
      }
    }
  }
}
