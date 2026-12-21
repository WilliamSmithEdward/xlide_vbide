/*
 * MDX laid out to be read:
 *
 *   WITH
 *       MEMBER [Measures].[Twice] AS [Measures].[Total Amount] * 2
 *   SELECT
 *       { [Measures].[Total Amount], [Measures].[Twice] } ON COLUMNS,
 *       NON EMPTY [Sales].[Region].Children ON ROWS
 *   FROM [Model]
 *   WHERE ( [Sales].[Product].&[Apples] )
 *
 *   - WITH, SELECT, FROM, WHERE and CELL PROPERTIES start lines; each MEMBER or SET of a WITH,
 *     and each axis of a SELECT, has a line of its own, one step in;
 *   - a call, a set or a tuple that fits on its line stays there; one that does not puts each
 *     item on a line of its own, one step in, and closes back under its start;
 *   - keywords in capitals; names, functions, strings and comments as written. A path
 *     ([Sales].[Region].&[North].Children) is never split.
 */

import { MDX_AXES, MDX_KEYWORDS, lexMdx, type MdxToken } from "./mdxLexer.js";

export interface MdxFormatOptions {
  readonly width?: number;
  readonly indent?: number;
}

type Node =
  | { readonly kind: "atom"; readonly text: string; readonly word: string | null; readonly tight: "both" | "after" | null; readonly token: MdxToken }
  | { readonly kind: "call"; readonly name: string; readonly args: Node[][]; readonly comments: boolean }
  | { readonly kind: "group"; readonly open: string; readonly close: string; readonly items: Node[][]; readonly comments: boolean }
  | { readonly kind: "comment"; readonly text: string; readonly line: boolean };

/** Words that start a line of their own. */
const CLAUSES = new Set(["WITH", "SELECT", "FROM", "WHERE", "CELL", "MEMBER", "SET"]);

export function formatMdx(text: string, options: MdxFormatOptions = {}): string {
  const width = options.width ?? 80;
  const unit = " ".repeat(options.indent ?? 4);
  const all = lexMdx(text);
  if (all.some((one) => one.unterminated)) return text;
  const unary = unaryMarks(all);
  const tokens = all.filter((one) => one.kind !== "space");

  let at = 0;
  // A path's tokens, joined: [Sales].[Region].&[North].Children. Ends before a call's "(".
  const readPath = (): { text: string; last: MdxToken } | null => {
    let s = "";
    let last: MdxToken | null = null;
    while (at < tokens.length) {
      const t = tokens[at]!;
      if (t.kind === "amp" && tokens[at + 1]?.kind === "bracket") {
        s += "&" + tokens[at + 1]!.text;
        last = tokens[at + 1]!;
        at += 2;
      } else if (t.kind === "bracket" || t.kind === "ident") {
        // A keyword stands alone, even before "(" (WHERE (...)), except as a part after a dot.
        if (t.kind === "ident" && s === "" && MDX_KEYWORDS.has(t.text.toUpperCase())) return null;
        s += t.text;
        last = t;
        at++;
      } else {
        break;
      }
      if (tokens[at]?.kind === "dot" && ["bracket", "ident", "amp"].includes(tokens[at + 1]?.kind ?? "")) {
        s += ".";
        at++;
        continue;
      }
      break;
    }
    return last ? { text: s, last } : null;
  };

  const parseList = (closer: string | null): Node[][] | null => {
    const items: Node[][] = [[]];
    while (at < tokens.length) {
      const t = tokens[at]!;
      if (closer !== null && t.text === closer) {
        at++;
        return items;
      }
      if (t.kind === "close" || t.kind === "braceClose") return null;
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
    if (t.kind === "bracket" || t.kind === "ident" || t.kind === "amp") {
      const start = at;
      const path = readPath();
      if (path) {
        if (tokens[at]?.kind === "open" && path.last.kind === "ident") {
          at++;
          const args = parseList(")");
          if (!args) return null;
          const empty = args.length === 1 && args[0]!.length === 0;
          return { kind: "call", name: path.text, args: empty ? [] : args, comments: hasComments(args) };
        }
        return { kind: "atom", text: path.text, word: null, tight: null, token: tokens[start]! };
      }
      at = start;
    }
    if (t.kind === "open" || t.kind === "braceOpen") {
      at++;
      const close = t.kind === "open" ? ")" : "}";
      const items = parseList(close);
      if (!items) return null;
      return { kind: "group", open: t.text, close, items, comments: hasComments(items) };
    }
    at++;
    if (t.kind === "ident" && MDX_KEYWORDS.has(t.text.toUpperCase())) {
      const word = t.text.toUpperCase();
      return { kind: "atom", text: word, word, tight: null, token: t };
    }
    // A method on a group's result: (...).Item(0) - the dot and what follows stay tight.
    const tight = t.kind === "dot" || t.text === ":" ? "both" : unary.has(t) ? "after" : null;
    return { kind: "atom", text: t.text, word: null, tight, token: t };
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

  const emitRun = (run: readonly Node[], indent: string): void => {
    let clause = "";
    for (let i = 0; i < run.length; i++) {
      const node = run[i]!;
      const prev = run[i - 1];
      if (node.kind === "atom" && node.word && CLAUSES.has(node.word)) {
        const word = node.word;
        if (word === "MEMBER" || word === "SET") {
          // Inside WITH, a definition; elsewhere (CREATE SET) part of the line.
          if (clause === "WITH") {
            newLine(indent + unit);
            line += word;
            continue;
          }
          appendAtom(node, prev);
          continue;
        }
        if (word === "CELL" && !(run[i + 1]?.kind === "atom" && (run[i + 1] as { word: string | null }).word === "PROPERTIES")) {
          appendAtom(node, prev);
          continue;
        }
        clause = word;
        newLine(indent);
        line += word;
        if (word === "WITH" || word === "SELECT") {
          flush();
          line = indent + unit;
        }
        continue;
      }
      if (node.kind === "comment") {
        if (line.trim().length > 0 && !line.endsWith(" ")) line += " ";
        line += node.text;
        if (node.line) newLine(indentOfLine(line) || indent);
        continue;
      }
      if (node.kind === "atom" && node.text === ",") {
        line += ",";
        // Between the axes of a SELECT: the next axis takes a line of its own.
        if (clause === "SELECT" && endsAxis(run, i)) newLine(indent + unit);
        continue;
      }
      if (node.kind === "atom") {
        appendAtom(node, prev);
        continue;
      }
      const flat = flatNode(node);
      const space = needsSpace(node, prev) && line.trim().length > 0;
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
    if (needsSpace(node, prev) && line.trim().length > 0) line += " ";
    line += node.text;
  };

  const emitBroken = (node: Extract<Node, { kind: "call" | "group" }>, indent: string): void => {
    const items = node.kind === "call" ? node.args : node.items;
    line += node.kind === "call" ? `${node.name}(` : node.open;
    if (items.length === 0) {
      line += node.kind === "call" ? ")" : node.close;
      return;
    }
    const inner = indent + unit;
    items.forEach((item, index) => {
      newLine(inner);
      emitRun(item, inner);
      if (index < items.length - 1) line += ",";
    });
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
      if (node.kind === "atom" && node.word && CLAUSES.has(node.word) && node.word !== "SET" && node.word !== "MEMBER") return null;
      const piece = flatNode(node);
      if (piece === null) return null;
      s += (needsSpace(node, run[i - 1]) ? " " : "") + piece;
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
        if (node.args.length === 0) return `${node.name}()`;
        const args = node.args.map(flatRun);
        return args.some((one) => one === null) ? null : `${node.name}(${args.join(", ")})`;
      }
      case "group": {
        if (node.comments) return null;
        if (node.items.length === 1 && node.items[0]!.length === 0) return node.open === "{" ? "{}" : "()";
        const items = node.items.map(flatRun);
        if (items.some((one) => one === null)) return null;
        return `${node.open} ${items.join(", ")} ${node.close}`;
      }
    }
  }
}

function hasComments(items: readonly Node[][]): boolean {
  return items.some((item) => item.some((node) => node.kind === "comment" || ((node.kind === "call" || node.kind === "group") && node.comments)));
}

function indentOfLine(line: string): string {
  return /^\s*/.exec(line)![0];
}

/** Whether a comma in a SELECT ends an axis: ON COLUMNS, ON 1 or ON AXIS(2) before it. */
function endsAxis(run: readonly Node[], i: number): boolean {
  const before = run[i - 1];
  const on = run[i - 2];
  const isOn = on?.kind === "atom" && on.word === "ON";
  if (!before || !isOn) return false;
  if (before.kind === "call") return before.name.toUpperCase() === "AXIS";
  return before.kind === "atom" && (MDX_AXES.has(before.text.toUpperCase()) || /^\d+$/.test(before.text));
}

/** Spacing: none before a comma, around a path's dot, after a sign, or around a range's colon. */
function needsSpace(node: Node, prev: Node | undefined): boolean {
  if (!prev) return false;
  if (node.kind === "atom" && (node.text === "," || node.tight === "both")) return false;
  if (prev.kind === "atom" && prev.tight !== null) return false;
  return true;
}

/** The minus and plus signs that are signs, not operators, so no space follows them. */
function unaryMarks(tokens: readonly MdxToken[]): Set<MdxToken> {
  const marks = new Set<MdxToken>();
  let prev: MdxToken | undefined;
  for (const token of tokens) {
    if (token.kind === "space" || token.kind === "comment") continue;
    if (token.kind === "operator" && (token.text === "-" || token.text === "+")
      && (!prev || prev.kind === "operator" || prev.kind === "open" || prev.kind === "comma" || prev.kind === "braceOpen"
        || (prev.kind === "ident" && MDX_KEYWORDS.has(prev.text.toUpperCase())))) {
      marks.add(token);
    }
    prev = token;
  }
  return marks;
}
