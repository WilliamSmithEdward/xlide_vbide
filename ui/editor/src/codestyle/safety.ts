/*
 * Semantic-equivalence safety gate: compares the normalized statement stream of the input
 * and formatted output so formatting can never return code with altered VBA meaning.
 */

import { stripTrailingWsc, stripWsc } from "./chars.js";
import { declarationItems, Document, LineKind, StatementKind, type Statement } from "./document.js";
import { OPERAND_WORDS } from "./keywords.js";
import { isTriviaToken, TokenKind, type Token } from "./lexer.js";
import { dateIdentity, numberValue } from "./literals.js";

export class SafetyError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "SafetyError";
  }
}

const GLUE_SENSITIVE = new Set(["&", "!", "#", "^", "."]);
const SEP = "sep";
const SAME_OPERATOR: Readonly<Record<string, string>> = {
  "=>": ">=",
  "=<": "<=",
  "><": "<>",
};

export function callsAName(tokens: readonly Token[], indices: readonly number[]): boolean {
  if (indices.length < 2) return false;
  const first = tokens[indices[0]!]!;
  if (first.kind !== TokenKind.KEYWORD || first.lower !== "call") return false;
  const target = tokens[indices[1]!]!;
  return (
    target.kind === TokenKind.IDENTIFIER ||
    target.kind === TokenKind.BRACKETED ||
    target.lower === "me"
  );
}

export function callArgumentParens(
  tokens: readonly Token[],
  indices: readonly number[],
): number | null {
  if (indices.length === 0 || tokens[indices[indices.length - 1]!]!.text !== ")") {
    return null;
  }
  let depth = 0;
  let opening = 0;
  for (let position = 0; position < indices.length; position++) {
    const tok = tokens[indices[position]!]!;
    if (tok.kind !== TokenKind.PUNCTUATION) continue;
    if (tok.text === "(") {
      if (depth === 0) opening = position;
      depth++;
    } else if (tok.text === ")") {
      depth--;
      if (depth === 0) {
        return position === indices.length - 1 ? opening : null;
      }
    }
  }
  return null;
}

export function callArgumentForm(tokens: readonly Token[], indices: readonly number[]): number[] {
  if (!callsAName(tokens, indices)) return [...indices];
  const rest = indices.slice(1);
  const opening = callArgumentParens(tokens, rest);
  if (opening === null) return rest;
  return [...rest.slice(0, opening), ...rest.slice(opening + 1, -1)];
}

function neighbour(tokens: readonly Token[], j: number, step: -1 | 1): Token | null {
  let k = j + step;
  while (k >= 0 && k < tokens.length) {
    const tok = tokens[k]!;
    if (tok.kind === TokenKind.NEWLINE) return null;
    if (tok.kind !== TokenKind.WHITESPACE && tok.kind !== TokenKind.CONTINUATION) {
      return tok;
    }
    k += step;
  }
  return null;
}

function isNameLikeToken(tok: Token): boolean {
  if (tok.kind === TokenKind.IDENTIFIER || tok.kind === TokenKind.BRACKETED) return true;
  return tok.kind === TokenKind.KEYWORD && OPERAND_WORDS.has(tok.lower);
}

function isOperandLikeToken(tok: Token): boolean {
  return (
    tok.kind === TokenKind.IDENTIFIER ||
    tok.kind === TokenKind.KEYWORD ||
    tok.kind === TokenKind.BRACKETED ||
    tok.kind === TokenKind.INTEGER ||
    tok.kind === TokenKind.FLOAT ||
    tok.kind === TokenKind.STRING ||
    tok.kind === TokenKind.DATE
  );
}

function isGlued(tokens: readonly Token[], j: number, step: -1 | 1): boolean {
  const k = j + step;
  if (k < 0 || k >= tokens.length) return false;
  const kind = tokens[k]!.kind;
  return (
    kind !== TokenKind.WHITESPACE &&
    kind !== TokenKind.CONTINUATION &&
    kind !== TokenKind.NEWLINE &&
    kind !== TokenKind.COMMENT
  );
}

export function glueSignature(
  tokens: readonly Token[],
  j: number,
): [boolean | null, boolean | null] {
  const tok = tokens[j]!;
  const prev = neighbour(tokens, j, -1);
  const nxt = neighbour(tokens, j, 1);
  const nameBefore =
    prev !== null &&
    (isNameLikeToken(prev) || ((tok.text === "!" || tok.text === ".") && prev.text === ")"));
  const before = nameBefore ? isGlued(tokens, j, -1) : null;
  let after: boolean | null;
  if (nxt === null || nxt.kind === TokenKind.COLON || nxt.kind === TokenKind.COMMENT) {
    after = null;
  } else if (tok.text === ".") {
    after = isGlued(tokens, j, 1);
  } else if (before) {
    after = isOperandLikeToken(nxt) ? isGlued(tokens, j, 1) : null;
  } else if (tok.text === "!") {
    after = isGlued(tokens, j, 1);
  } else {
    after = null;
  }
  return [before, after];
}

function commentBody(text: string): string {
  let body: string;
  if (text.slice(0, 3).toLowerCase() === "rem") {
    body = text.slice(3);
  } else if (text.startsWith("'")) {
    body = text.slice(1);
  } else {
    body = text;
  }
  const lines = body.replace(/\r\n/g, "\n").replace(/\r/g, "\n").split("\n");
  return stripWsc(lines.map((line) => stripTrailingWsc(line)).join("\n"));
}

function pinnedName(tokens: readonly Token[], statement: Statement): number | null {
  if (statement.kind !== StatementKind.DECLARE || statement.name === null) return null;
  for (const j of statement.tokens) {
    if (tokens[j]!.kind === TokenKind.IDENTIFIER && tokens[j]!.lower === "alias") {
      return null;
    }
  }
  return statement.name;
}

function pushTokenItems(out: string[], doc: Document, j: number, exact: boolean): void {
  const tok = doc.tokens[j]!;
  const kind = tok.kind;
  if (kind === TokenKind.KEYWORD || kind === TokenKind.IDENTIFIER) {
    if (exact) {
      out.push(`name:${tok.text}`);
    } else if (kind === TokenKind.KEYWORD && tok.lower === "endif") {
      out.push("word:end");
      out.push("word:if");
    } else {
      out.push(`word:${tok.key}`);
    }
    return;
  }
  if (kind === TokenKind.INTEGER || kind === TokenKind.FLOAT) {
    const val = numberValue(tok.text);
    if (val !== null) {
      out.push(
        `number:${val.type}:${typeof val.value === "bigint" ? val.value.toString() : Object.is(val.value, -0) ? "0" : String(val.value)}`,
      );
    } else {
      out.push(`number-text:${tok.text}`);
    }
    return;
  }
  if (kind === TokenKind.DATE) {
    out.push(`date:${dateIdentity(tok.text)}`);
    return;
  }
  if (kind === TokenKind.OPERATOR || kind === TokenKind.PUNCTUATION) {
    if (GLUE_SENSITIVE.has(tok.text)) {
      const [before, after] = glueSignature(doc.tokens, j);
      out.push(`${kind}:${tok.text}:${String(before)}:${String(after)}`);
    } else {
      out.push(`${kind}:${SAME_OPERATOR[tok.text] ?? tok.text}`);
    }
    return;
  }
  if (kind === TokenKind.UNKNOWN) {
    out.push(
      `unknown:${tok.text}:${String(isGlued(doc.tokens, j, -1))}:${String(isGlued(doc.tokens, j, 1))}`,
    );
    return;
  }
  out.push(`${kind}:${tok.text}`);
}

function singleIfAsBlock(doc: Document, statement: Statement): string[] | null {
  const tokens = doc.tokens;
  const indices = statement.tokens;
  let depth = 0;
  let thenAt: number | null = null;
  for (let position = 0; position < indices.length; position++) {
    const tok = tokens[indices[position]!]!;
    if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
      depth += tok.text === "(" ? 1 : -1;
    } else if (depth === 0 && tok.kind === TokenKind.KEYWORD && tok.lower === "then") {
      thenAt = position;
      break;
    }
  }
  if (thenAt === null) return null;
  const body = indices.slice(thenAt + 1);
  if (
    body.length > 0 &&
    tokens[body[0]!]!.kind === TokenKind.KEYWORD &&
    tokens[body[0]!]!.lower === "if"
  ) {
    return null;
  }
  const items: string[] = [];
  for (let i = 0; i <= thenAt; i++) {
    pushTokenItems(items, doc, indices[i]!, false);
  }
  items.push(SEP);
  depth = 0;
  for (const j of body) {
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.PUNCTUATION && (tok.text === "(" || tok.text === ")")) {
      depth += tok.text === "(" ? 1 : -1;
    }
    if (tok.kind === TokenKind.COLON) {
      items.push(SEP);
    } else if (depth === 0 && tok.kind === TokenKind.KEYWORD && tok.lower === "else") {
      items.push(SEP, "word:else", SEP);
    } else {
      pushTokenItems(items, doc, j, false);
    }
  }
  items.push(SEP, "word:end", "word:if", SEP);
  return items;
}

export interface SafetyOptions {
  readonly allowOptionExplicit?: boolean;
  readonly allowNextVariable?: boolean;
  readonly allowDeclarationHoisting?: boolean;
}

function isSingleVarNext(tokens: readonly Token[], statement: Statement): boolean {
  if (statement.kind !== StatementKind.NEXT || statement.tokens.length < 2) return false;
  for (let i = 1; i < statement.tokens.length; i++) {
    const tok = tokens[statement.tokens[i]!]!;
    if (tok.kind === TokenKind.PUNCTUATION && tok.text === ",") return false;
  }
  return true;
}

function isModuleOptionExplicit(doc: Document): boolean {
  const tokens = doc.tokens;
  for (const line of doc.lines) {
    if (line.kind !== LineKind.CODE) continue;
    for (const statement of line.statements) {
      if (statement.kind === StatementKind.PROC_START) return false;
      if (
        statement.kind === StatementKind.OPTION &&
        statement.tokens.length >= 2 &&
        tokens[statement.tokens[0]!]!.lower === "option" &&
        tokens[statement.tokens[1]!]!.lower === "explicit"
      ) {
        return true;
      }
    }
  }
  return false;
}

export function signatureDoc(doc: Document, options?: SafetyOptions): string[] {
  const tokens = doc.tokens;
  const out: string[] = [];
  const allowNextVar = options?.allowNextVariable === true;
  const allowHoist = options?.allowDeclarationHoisting === true;
  const push = (item: string): void => {
    if (item === SEP && (out.length === 0 || out[out.length - 1] === SEP)) return;
    out.push(item);
  };
  const pushAll = (items: readonly string[]): void => {
    for (let i = 0; i < items.length; i++) {
      push(items[i]!);
    }
  };

  let inProc = false;
  let condDepth = 0;
  let procDimSigs: string[] = [];
  const flushProcDims = (): void => {
    if (procDimSigs.length === 0) return;
    procDimSigs.sort();
    for (const sig of procDimSigs) {
      push(sig);
      push(SEP);
    }
    procDimSigs = [];
  };

  for (const line of doc.lines) {
    if (line.kind === LineKind.BLANK) continue;
    if (line.kind === LineKind.DIRECTIVE) {
      for (const st of line.statements) {
        if (st.kind === StatementKind.CC_IF) condDepth++;
        else if (st.kind === StatementKind.CC_END_IF && condDepth > 0) condDepth--;
      }
    }
    if (line.kind === LineKind.ATTRIBUTE) {
      const parts: string[] = [];
      for (let j = line.first; j < line.stop; j++) {
        const tok = tokens[j]!;
        if (!isTriviaToken(tok) && tok.kind !== TokenKind.NEWLINE) {
          parts.push(tok.kind === TokenKind.COMMENT ? commentBody(tok.text) : tok.text);
        }
      }
      push(`attribute:${JSON.stringify(parts)}`);
      push(SEP);
      continue;
    }

    if (line.label !== null) {
      const label = tokens[line.label]!;
      if (label.kind === TokenKind.INTEGER) {
        push(`line-number:${BigInt(label.text).toString()}`);
      } else {
        push(`label:${label.key}`);
      }
      push(SEP);
    }
    let lastStatementHoisted = false;
    for (const statement of line.statements) {
      lastStatementHoisted = false;
      if (statement.kind === StatementKind.PROC_START) {
        inProc = true;
        condDepth = 0;
        procDimSigs = [];
      } else if (statement.kind === StatementKind.PROC_END) {
        flushProcDims();
        inProc = false;
      }
      if (
        allowHoist &&
        inProc &&
        condDepth === 0 &&
        line.kind === LineKind.CODE &&
        line.label === null &&
        statement.kind === StatementKind.VARIABLES &&
        statement.tokens.length > 0 &&
        tokens[statement.tokens[0]!]!.lower === "dim"
      ) {
        const decl = declarationItems(tokens, statement);
        if (decl !== null && decl[1].length > 1) {
          const [keywords, items] = decl;
          for (const item of items) {
            const buf: string[] = [];
            for (const j of keywords) pushTokenItems(buf, doc, j, false);
            for (const j of item) pushTokenItems(buf, doc, j, false);
            procDimSigs.push(`hoist-dim:${buf.join("\0")}`);
          }
        } else {
          const buf: string[] = [];
          for (const j of statement.tokens) pushTokenItems(buf, doc, j, false);
          procDimSigs.push(`hoist-dim:${buf.join("\0")}`);
        }
        lastStatementHoisted = true;
        continue;
      }
      if (allowNextVar && isSingleVarNext(tokens, statement)) {
        push("word:next");
        push(SEP);
        continue;
      }
      const decl = declarationItems(tokens, statement);
      if (decl !== null && decl[1].length > 1) {
        const [keywords, items] = decl;
        for (const item of items) {
          for (const j of keywords) pushTokenItems(out, doc, j, false);
          for (const j of item) pushTokenItems(out, doc, j, false);
          push(SEP);
        }
        continue;
      }
      const pinned = pinnedName(tokens, statement);
      const singleIf = statement.kind === StatementKind.IF_SINGLE;
      if (singleIf) {
        const expanded = singleIfAsBlock(doc, statement);
        if (expanded !== null) {
          pushAll(expanded);
          continue;
        }
      }
      let first = true;
      const indices = callArgumentForm(tokens, statement.tokens);
      for (let position = 0; position < indices.length; position++) {
        const j = indices[position]!;
        const tok = tokens[j]!;
        if (first && tok.kind === TokenKind.KEYWORD && tok.lower === "let") {
          first = false;
          continue;
        }
        first = false;
        if (tok.kind === TokenKind.COLON) {
          push(singleIf ? "colon" : SEP);
          continue;
        }
        pushTokenItems(out, doc, j, position === pinned);
      }
      push(SEP);
    }
    if (line.comment !== null) {
      if (lastStatementHoisted) {
        procDimSigs.push(`hoist-comment:${commentBody(tokens[line.comment]!.text)}`);
      } else {
        push(`comment:${commentBody(tokens[line.comment]!.text)}`);
      }
    }
    push(SEP);
  }
  flushProcDims();

  return out;
}

export function signature(text: string): string[] {
  return signatureDoc(new Document(text));
}

function stripAddedModuleOptionExplicit(items: string[]): string[] {
  for (let i = 0; i + 1 < items.length; i++) {
    const item = items[i]!;
    if (item === "word:sub" || item === "word:function" || item === "word:property") {
      break;
    }
    if (item === "word:option" && items[i + 1] === "word:explicit") {
      const removeCount = items[i + 2] === SEP ? 3 : 2;
      return [...items.slice(0, i), ...items.slice(i + removeCount)];
    }
  }
  return items;
}

export function firstDifferenceDocs(
  beforeDoc: Document,
  afterDoc: Document,
  options?: SafetyOptions,
): string | null {
  const a = signatureDoc(beforeDoc, options);
  let b = signatureDoc(afterDoc, options);
  if (
    options?.allowOptionExplicit &&
    !isModuleOptionExplicit(beforeDoc) &&
    isModuleOptionExplicit(afterDoc)
  ) {
    b = stripAddedModuleOptionExplicit(b);
  }
  const minLen = Math.min(a.length, b.length);
  for (let i = 0; i < minLen; i++) {
    if (a[i] !== b[i]) {
      return `item ${i}: ${JSON.stringify(a[i])} became ${JSON.stringify(b[i])}`;
    }
  }
  if (a.length !== b.length) {
    return `statement stream length changed from ${a.length} to ${b.length}`;
  }
  return null;
}

export function firstDifference(
  before: string,
  after: string,
  options?: SafetyOptions,
): string | null {
  return firstDifferenceDocs(new Document(before), new Document(after), options);
}
