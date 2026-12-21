/*
 * DAX laid out the way DAX Formatter (daxformatter.com, which DAX Studio sends code to) lays it
 * out, without sending the code anywhere:
 *
 *   - a call that fits on its line stays there, spaced: SUM ( Sales[Amount] );
 *   - one that does not puts each argument on a line of its own, four spaces in, and its closing
 *     parenthesis back under its name;
 *   - VAR and RETURN, and a query's DEFINE, MEASURE, EVALUATE and ORDER BY, start lines;
 *   - function names and keywords in capitals; names, strings and comments as written.
 *
 * Comments are kept where they were; a line comment ends its line.
 */

import { DAX_KEYWORDS, lexDax, type DaxToken } from "./daxLexer.js";

export interface DaxFormatOptions {
  /** The widest a line is let to run before a call is broken over lines. */
  readonly width?: number;
  readonly indent?: number;
}

type Node =
  | { readonly kind: "atom"; readonly token: DaxToken; readonly text: string }
  | { readonly kind: "call"; readonly name: string; readonly args: Node[][]; readonly comments: boolean }
  | { readonly kind: "group"; readonly open: string; readonly close: string; readonly items: Node[][]; readonly comments: boolean }
  | { readonly kind: "comment"; readonly text: string; readonly line: boolean };

/** Words that begin a line of their own in a query or a measure. */
const LINE_WORDS = new Set(["DEFINE", "EVALUATE", "MEASURE", "VAR", "RETURN", "ORDER", "START", "COLUMN", "TABLE"]);

/** Formats DAX; text it cannot read (an open bracket, an unclosed parenthesis) comes back as it was. */
export function formatDax(text: string, options: DaxFormatOptions = {}): string {
  const width = options.width ?? 80;
  const unit = " ".repeat(options.indent ?? 4);
  const all = lexDax(text);
  markUnary(all);
  const tokens = all.filter((one) => one.kind !== "space");
  if (tokens.some((one) => one.unterminated)) return text;

  let at = 0;
  const parseList = (closer: string | null): Node[][] | null => {
    const items: Node[][] = [[]];
    while (at < tokens.length) {
      const t = tokens[at]!;
      if (closer !== null && t.text === closer) {
        at++;
        return items;
      }
      if (t.kind === "close" || t.kind === "braceClose") return null; // the wrong closer
      if (t.kind === "comma" && closer !== null) {
        at++;
        items.push([]);
        continue;
      }
      const node = parseNode();
      if (!node) return null;
      items[items.length - 1]!.push(node);
    }
    return closer === null ? items : null;
  };
  const parseNode = (): Node | null => {
    const t = tokens[at]!;
    if (t.kind === "comment") {
      at++;
      return { kind: "comment", text: t.text.trimEnd(), line: !t.text.startsWith("/*") };
    }
    if (t.kind === "ident" && tokens[at + 1]?.kind === "open" && (!DAX_KEYWORDS.has(t.text.toUpperCase()) || ["TRUE", "FALSE", "NOT"].includes(t.text.toUpperCase()))) {
      at += 2;
      const args = parseList(")");
      if (!args) return null;
      const empty = args.length === 1 && args[0]!.length === 0;
      return { kind: "call", name: t.text.toUpperCase(), args: empty ? [] : args, comments: hasComments(args) };
    }
    if (t.kind === "open" || t.kind === "braceOpen") {
      at++;
      const close = t.kind === "open" ? ")" : "}";
      const items = parseList(close);
      if (!items) return null;
      return { kind: "group", open: t.text, close, items, comments: hasComments(items) };
    }
    at++;
    const word = t.kind === "ident" && DAX_KEYWORDS.has(t.text.toUpperCase()) ? t.text.toUpperCase() : t.text;
    return { kind: "atom", token: t, text: word };
  };

  const top = parseList(null);
  if (!top || at < tokens.length) return text;
  const nodes = top[0] ?? [];

  const out: string[] = [];
  let line = "";
  const flush = (): void => {
    out.push(line.trimEnd());
    line = "";
  };
  const newLine = (indent: string): void => {
    if (line.trim().length > 0) flush();
    line = indent;
  };

  /** One run of nodes on the current line and as many after as it needs. */
  const emitRun = (run: readonly Node[], indent: string): void => {
    for (let i = 0; i < run.length; i++) {
      const node = run[i]!;
      const prev = i > 0 ? run[i - 1] : undefined;
      if (node.kind === "atom" && node.token.kind === "ident" && LINE_WORDS.has(node.text)) {
        const word = node.text;
        // ORDER BY and START AT are one thing each; TABLE and COLUMN start lines only in DEFINE.
        if ((word === "TABLE" || word === "COLUMN") && !(prev === undefined || isLineEnd(run, i))) {
          appendAtom(node, prev);
          continue;
        }
        const stepIn = word === "MEASURE" || word === "TABLE" || word === "COLUMN" || (word === "VAR" && indentOfDefine(run, i));
        const depth = stepIn ? indent + unit : indent;
        newLine(depth);
        line += word;
        if (word === "EVALUATE" || word === "DEFINE") {
          flush();
          line = word === "DEFINE" ? indent + unit : indent;
        }
        continue;
      }
      if (node.kind === "comment") {
        if (line.trim().length > 0 && !line.endsWith(" ")) line += " ";
        line += node.text;
        if (node.line) newLine(indent);
        continue;
      }
      if (node.kind === "atom") {
        // After a measure's "=" its expression starts on the next line, one step in.
        if (node.text === "=" && isDefinitionEquals(run, i)) {
          line += " =";
          const depth = indentOfLine(line) + unit;
          const rest = run.slice(i + 1, nextLineWord(run, i + 1));
          const flat = flatRun(rest);
          if (flat !== null && depth.length + flat.length <= width && !isMeasureDefinition(run, i)) {
            line += " ";
            emitRun(rest, depth);
          } else {
            newLine(depth);
            emitRun(rest, depth);
          }
          i = nextLineWord(run, i + 1) - 1;
          continue;
        }
        appendAtom(node, prev);
        continue;
      }
      // A call or a group: on this line when it fits, else broken.
      const flat = flatNode(node);
      const space = needsSpaceBefore(node, prev) && line.trim().length > 0;
      const room = width - line.length - (space ? 1 : 0);
      if (space) line += " ";
      if (flat !== null && flat.length <= room) {
        line += flat;
        continue;
      }
      emitBroken(node, indentOfLine(line));
    }
  };

  const appendAtom = (node: Extract<Node, { kind: "atom" }>, prev: Node | undefined): void => {
    if (needsSpaceBefore(node, prev) && line.trim().length > 0) line += " ";
    line += node.text;
  };

  const emitBroken = (node: Extract<Node, { kind: "call" | "group" }>, indent: string): void => {
    const items = node.kind === "call" ? node.args : node.items;
    line += node.kind === "call" ? `${node.name} (` : node.open;
    if (items.length === 0) {
      line += node.kind === "call" ? ")" : node.close;
      return;
    }
    const inner = indent + unit;
    for (let index = 0; index < items.length; index++) {
      const item = items[index]!;
      newLine(inner);
      // A name and its value stay together: "Total", [Total Amount].
      const following = items[index + 1];
      const flatNext = following ? flatRun(following) : null;
      if (isLoneString(item) && following && flatNext !== null && inner.length + flatRun(item)!.length + 2 + flatNext.length <= width) {
        line += `${flatRun(item)}, ${flatNext}`;
        index++;
      } else {
        emitRun(item, inner);
      }
      if (index < items.length - 1) line += ",";
    }
    newLine(indent);
    line += node.kind === "call" ? ")" : node.close;
  };

  emitRun(nodes, "");
  if (line.trim().length > 0) flush();
  return out.join("\n").replace(/\n{3,}/g, "\n\n").trim() + (text.endsWith("\n") ? "\n" : "");

  function flatRun(run: readonly Node[]): string | null {
    let s = "";
    for (let i = 0; i < run.length; i++) {
      const node = run[i]!;
      if (node.kind === "comment" && node.line) return null;
      if (node.kind === "atom" && node.token.kind === "ident" && LINE_WORDS.has(node.text) && node.text !== "TABLE" && node.text !== "COLUMN") return null;
      const piece = flatNode(node);
      if (piece === null) return null;
      s += (needsSpaceBefore(node, run[i - 1]) ? " " : "") + piece;
    }
    return s;
  }

  function flatNode(node: Node): string | null {
    switch (node.kind) {
      case "atom":
        return node.text;
      case "comment":
        return node.line ? null : node.text;
      case "call": {
        if (node.comments) return null;
        if (node.args.length === 0) return `${node.name} ()`;
        const args = node.args.map(flatRun);
        return args.some((one) => one === null) ? null : `${node.name} ( ${args.join(", ")} )`;
      }
      case "group": {
        if (node.comments) return null;
        const items = node.items.map(flatRun);
        if (items.some((one) => one === null)) return null;
        const body = items.join(", ");
        return node.open === "{" ? `{ ${body} }` : `( ${body} )`;
      }
    }
  }
}

function isLoneString(item: readonly Node[]): boolean {
  return item.length === 1 && item[0]!.kind === "atom" && item[0]!.token.kind === "string";
}

function hasComments(items: readonly Node[][]): boolean {
  return items.some((item) => item.some((node) => node.kind === "comment" || ((node.kind === "call" || node.kind === "group") && node.comments)));
}

function indentOfLine(line: string): string {
  return /^\s*/.exec(line)![0];
}

/** Whether a word starts its line: nothing before it on the run but line words. */
function isLineEnd(run: readonly Node[], i: number): boolean {
  const prev = run[i - 1];
  return prev?.kind === "atom" && prev.token.kind === "ident" && (prev.text === "DEFINE" || prev.text === "EVALUATE");
}

/** A VAR inside a DEFINE block sits one step in, like MEASURE. */
function indentOfDefine(run: readonly Node[], i: number): boolean {
  for (let k = i - 1; k >= 0; k--) {
    const node = run[k]!;
    if (node.kind === "atom" && node.token.kind === "ident") {
      if (node.text === "DEFINE" || node.text === "MEASURE") return true;
      if (node.text === "EVALUATE" || node.text === "RETURN") return false;
    }
  }
  return false;
}

/** The "=" of MEASURE T[M] = ..., VAR x = ..., TABLE t = ... or COLUMN T[C] = ...: a definition's. */
function isDefinitionEquals(run: readonly Node[], i: number): boolean {
  for (let k = i - 1; k >= 0 && k >= i - 3; k--) {
    const node = run[k]!;
    if (node.kind === "atom" && node.token.kind === "ident" && ["MEASURE", "VAR", "TABLE", "COLUMN"].includes(node.text)) return true;
  }
  return false;
}

/** MEASURE's expression always takes the next line, as DAX Formatter writes it. */
function isMeasureDefinition(run: readonly Node[], i: number): boolean {
  for (let k = i - 1; k >= 0 && k >= i - 3; k--) {
    const node = run[k]!;
    if (node.kind === "atom" && node.token.kind === "ident" && (node.text === "MEASURE" || node.text === "COLUMN" || node.text === "TABLE")) return true;
  }
  return false;
}

/** Where the next line word is, from an index: the end of a definition's expression. */
function nextLineWord(run: readonly Node[], from: number): number {
  for (let k = from; k < run.length; k++) {
    const node = run[k]!;
    if (node.kind === "atom" && node.token.kind === "ident" && LINE_WORDS.has(node.text) && node.text !== "TABLE" && node.text !== "COLUMN") return k;
  }
  return run.length;
}

/** Spacing between two things on a line: none inside Table[Column], around a unary minus, before a comma. */
function needsSpaceBefore(node: Node, prev: Node | undefined): boolean {
  if (!prev) return false;
  if (node.kind === "atom" && node.token.kind === "bracket" && prev.kind === "atom"
    && (prev.token.kind === "quoted" || prev.token.kind === "ident") && prev.token.end === node.token.start) {
    return false;
  }
  if (prev.kind === "atom" && prev.token.kind === "operator" && (prev.text === "-" || prev.text === "+") && isUnary(prev)) return false;
  return true;
}

const unaryMarks = new WeakSet<DaxToken>();

function isUnary(node: Extract<Node, { kind: "atom" }>): boolean {
  return unaryMarks.has(node.token);
}

/** Marks the minus and plus signs that are signs, not operators, so no space follows them. */
function markUnary(tokens: readonly DaxToken[]): void {
  let prev: DaxToken | undefined;
  for (const token of tokens) {
    if (token.kind === "space" || token.kind === "comment") continue;
    if (token.kind === "operator" && (token.text === "-" || token.text === "+")
      && (!prev || prev.kind === "operator" || prev.kind === "open" || prev.kind === "comma" || prev.kind === "braceOpen"
        || (prev.kind === "ident" && DAX_KEYWORDS.has(prev.text.toUpperCase())))) {
      unaryMarks.add(token);
    }
    prev = token;
  }
}
