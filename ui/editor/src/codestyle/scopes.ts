/*
 * Module and procedure declaration scopes for identifier-case and DLL entry-point pinning.
 */

import { bisectRight, Document, LineKind, StatementKind, type Statement } from "./document.js";
import { isWordToken, TokenKind } from "./lexer.js";

const LEADING_DECLARATION_WORDS = new Set([
  "dim",
  "private",
  "public",
  "global",
  "static",
  "const",
  "redim",
  "preserve",
  "withevents",
  "shared",
]);

const PARAMETER_WORDS = new Set(["optional", "byval", "byref", "paramarray"]);

export interface ProcedureScope {
  readonly firstLine: number;
  lastLine: number;
  readonly names: Map<string, string>;
}

export class Declarations {
  readonly module = new Map<string, string>();
  readonly procedures: ProcedureScope[] = [];
  readonly procedureStarts: number[] = [];
  readonly pinned = new Set<number>();
  readonly publicNames = new Map<string, string>();
  readonly anywhere = new Map<string, string>();
  readonly members = new Set<number>();
  readonly memberNames = new Map<string, string>();
  readonly parameters = new Map<string, string>();

  scopeAt(lineIndex: number): ProcedureScope | null {
    const i = bisectRight(this.procedureStarts, lineIndex) - 1;
    if (i >= 0) {
      const scope = this.procedures[i]!;
      if (scope.firstLine <= lineIndex && lineIndex <= scope.lastLine) {
        return scope;
      }
    }
    return null;
  }

  spelling(lower: string, lineIndex: number): string | null {
    const scope = this.scopeAt(lineIndex);
    if (scope !== null && scope.names.has(lower)) {
      return scope.names.get(lower)!;
    }
    return this.module.get(lower) ?? null;
  }
}

export function entryPoint(doc: Document, statement: Statement): number | null {
  if (statement.kind !== StatementKind.DECLARE) return null;
  if (statement.name === null || statement.name >= statement.tokens.length) return null;
  for (const j of statement.tokens) {
    if (doc.tokens[j]!.lower === "alias") return null;
  }
  return statement.tokens[statement.name]!;
}

function nameToken(doc: Document, statement: Statement): number | null {
  if (statement.name === null || statement.name >= statement.tokens.length) return null;
  const j = statement.tokens[statement.name]!;
  return doc.tokens[j]!.kind === TokenKind.IDENTIFIER ? j : null;
}

function variableNames(doc: Document, statement: Statement): number[] {
  const tokens = doc.tokens;
  const names: number[] = [];
  let depth = 0;
  let expectName = true;
  for (const j of statement.tokens) {
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.PUNCTUATION) {
      if (tok.text === "(") depth++;
      else if (tok.text === ")") depth--;
      else if (tok.text === "," && depth === 0) expectName = true;
      continue;
    }
    if (!expectName || depth !== 0) continue;
    if (isWordToken(tok) && LEADING_DECLARATION_WORDS.has(tok.lower)) continue;
    if (tok.kind === TokenKind.IDENTIFIER) {
      names.push(j);
    }
    expectName = false;
  }
  return names;
}

function parameterNames(doc: Document, statement: Statement): number[] {
  const tokens = doc.tokens;
  const indices = statement.tokens;
  const start = statement.name ?? 0;
  let openAt: number | null = null;
  for (let k = start; k < indices.length; k++) {
    const tok = tokens[indices[k]!]!;
    if (tok.kind === TokenKind.PUNCTUATION && tok.text === "(") {
      openAt = k;
      break;
    }
  }
  if (openAt === null) return [];
  const names: number[] = [];
  let depth = 0;
  let expectName = true;
  for (let k = openAt; k < indices.length; k++) {
    const tok = tokens[indices[k]!]!;
    if (tok.kind === TokenKind.PUNCTUATION) {
      if (tok.text === "(") {
        depth++;
        continue;
      }
      if (tok.text === ")") {
        depth--;
        if (depth === 0) break;
        continue;
      }
      if (tok.text === "," && depth === 1) {
        expectName = true;
        continue;
      }
    }
    if (depth !== 1 || !expectName) continue;
    if (isWordToken(tok) && PARAMETER_WORDS.has(tok.lower)) continue;
    if (tok.kind === TokenKind.IDENTIFIER) {
      names.push(indices[k]!);
    }
    expectName = false;
  }
  return names;
}

export function collectDeclarations(doc: Document, moduleKind: string | null = null): Declarations {
  const decl = new Declarations();
  const tokens = doc.tokens;
  let scope: ProcedureScope | null = null;
  let enumPublic: boolean | null = null;
  let inType = false;

  const add = (target: Map<string, string>, j: number, replaces = true): void => {
    const tok = tokens[j]!;
    if (tok.kind === TokenKind.IDENTIFIER) {
      if (replaces) {
        target.set(tok.key, tok.text);
        decl.anywhere.set(tok.key, tok.text);
      } else {
        if (!target.has(tok.key)) target.set(tok.key, tok.text);
        if (!decl.anywhere.has(tok.key)) decl.anywhere.set(tok.key, tok.text);
      }
    }
  };

  const addModule = (j: number, isPublic: boolean, member = false): void => {
    add(decl.module, j);
    if (isPublic) add(decl.publicNames, j);
    if (member) add(decl.memberNames, j);
  };

  const standard = moduleKind === null || moduleKind === "standard";
  for (const line of doc.lines) {
    if (line.kind === LineKind.DIRECTIVE && line.statements.length > 0) {
      const st = line.statements[0]!;
      if (st.kind === StatementKind.CC_CONST && st.tokens.length > 2) {
        add(decl.module, st.tokens[2]!);
      }
      continue;
    }
    if (line.kind !== LineKind.CODE) continue;
    if (
      line.label !== null &&
      scope !== null &&
      tokens[line.label]!.kind === TokenKind.IDENTIFIER
    ) {
      add(scope.names, line.label);
    }
    for (const statement of line.statements) {
      const kind = statement.kind;
      let firstWord: string | undefined;
      for (const j of statement.tokens) {
        if (isWordToken(tokens[j]!)) {
          firstWord = tokens[j]!.lower;
          break;
        }
      }
      const isPrivate = firstWord === "private" || firstWord === "dim";
      if (kind === StatementKind.PROC_START) {
        const name = nameToken(doc, statement);
        if (name !== null) {
          addModule(name, standard && !isPrivate, !isPrivate);
        }
        scope = {
          firstLine: line.index,
          lastLine: doc.lines.length - 1,
          names: new Map<string, string>(),
        };
        decl.procedures.push(scope);
        decl.procedureStarts.push(line.index);
        for (const j of parameterNames(doc, statement)) {
          add(scope.names, j);
          add(decl.parameters, j);
        }
      } else if (kind === StatementKind.PROC_END) {
        if (scope !== null) scope.lastLine = line.index;
        scope = null;
      } else if (kind === StatementKind.VARIABLES) {
        const redim = firstWord === "redim";
        for (const j of variableNames(doc, statement)) {
          if (scope !== null) {
            add(scope.names, j, !redim);
          } else {
            const exposed = firstWord === "public" || firstWord === "global";
            addModule(j, standard && exposed, exposed);
          }
        }
      } else if (kind === StatementKind.DECLARE) {
        const entry = entryPoint(doc, statement);
        if (entry !== null) decl.pinned.add(entry);
        const name = nameToken(doc, statement);
        if (name !== null) {
          addModule(name, standard && !isPrivate);
          for (const j of parameterNames(doc, statement)) {
            add(decl.parameters, j);
          }
        }
      } else if (
        kind === StatementKind.TYPE_START ||
        kind === StatementKind.ENUM_START ||
        kind === StatementKind.EVENT
      ) {
        const name = nameToken(doc, statement);
        if (name !== null) {
          addModule(name, standard && !isPrivate, kind === StatementKind.EVENT);
        }
        if (kind === StatementKind.ENUM_START) {
          enumPublic = standard && !isPrivate;
        }
        inType = kind === StatementKind.TYPE_START;
      } else if (kind === StatementKind.ENUM_END) {
        enumPublic = null;
      } else if (kind === StatementKind.TYPE_END) {
        inType = false;
      } else if (inType && kind === StatementKind.OTHER && statement.tokens.length > 0) {
        const first = statement.tokens[0]!;
        if (tokens[first]!.kind === TokenKind.IDENTIFIER) {
          decl.members.add(first);
          decl.anywhere.set(tokens[first]!.key, tokens[first]!.text);
          decl.memberNames.set(tokens[first]!.key, tokens[first]!.text);
        }
      } else if (
        enumPublic !== null &&
        kind === StatementKind.OTHER &&
        statement.tokens.length > 0
      ) {
        const first = statement.tokens[0]!;
        if (tokens[first]!.kind === TokenKind.IDENTIFIER) {
          addModule(first, enumPublic, true);
        }
      }
    }
  }
  return decl;
}
