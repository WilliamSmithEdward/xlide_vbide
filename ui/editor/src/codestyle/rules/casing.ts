/*
 * Casing rules: keyword-case and identifier-case.
 * Ported from pyPrettyVBA (src/pyprettyvba/rules/casing.py).
 */

import { contextualKeywords } from "../contextual.js";
import { Document, LineKind, StatementKind } from "../document.js";
import { canonicalKeyword } from "../keywords.js";
import { nameKey, TokenKind } from "../lexer.js";
import { builtinNames, libraryNames, memberNames } from "../names.js";
import { collectDeclarations, Declarations, entryPoint } from "../scopes.js";
import { FormatContext, Rule, type Finding, type OptionValue, type RuleDescriptor } from "./base.js";

function isDebugMember(doc: Document, j: number): boolean {
  const dot = doc.prevCode(j);
  const obj = dot !== null ? doc.prevCode(dot) : null;
  return obj !== null && doc.tokens[obj]!.lower === "debug";
}

function isGluedToUnknown(tokens: readonly import("../lexer.js").Token[], j: number): boolean {
  const tok = tokens[j]!;
  return (
    (j > 0 && tokens[j - 1]!.kind === TokenKind.UNKNOWN && tokens[j - 1]!.end === tok.start) ||
    (j + 1 < tokens.length &&
      tokens[j + 1]!.kind === TokenKind.UNKNOWN &&
      tokens[j + 1]!.start === tok.end)
  );
}

class KeywordCaseRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    const contextual = contextualKeywords(doc);
    const expand = Boolean(this.settings["expand-endif"]);
    for (const line of doc.lines) {
      if (line.kind === LineKind.BLANK || line.kind === LineKind.ATTRIBUTE) continue;
      const deftype = line.statements.some((s) => s.kind === StatementKind.DEFTYPE);
      const pinned = new Set<number>();
      for (const s of line.statements) {
        const ep = entryPoint(doc, s);
        if (ep !== null) pinned.add(ep);
      }
      for (let j = line.first; j < line.stop; j++) {
        const tok = tokens[j]!;
        if (pinned.has(j)) continue;
        let wanted: string;
        if (tok.kind === TokenKind.KEYWORD) {
          if (doc.isMemberName(j) && !isDebugMember(doc, j)) continue;
          if (isGluedToUnknown(tokens, j)) continue;
          if (tok.lower === "endif" && expand) {
            wanted = "End If";
          } else {
            wanted = canonicalKeyword(tok.text) ?? tok.text;
          }
        } else if (tok.kind === TokenKind.IDENTIFIER) {
          if (isGluedToUnknown(tokens, j)) continue;
          if (contextual.has(j)) {
            wanted = contextual.get(j)!;
          } else if (deftype && tok.text.length === 1 && /^[A-Za-z]$/.test(tok.text)) {
            wanted = tok.text.toUpperCase();
          } else {
            continue;
          }
        } else if (
          tok.kind === TokenKind.COMMENT &&
          tok.text.slice(0, 3).toLowerCase() === "rem" &&
          tok.text.slice(0, 3) !== "Rem"
        ) {
          yield {
            start: tok.start,
            end: tok.start + 3,
            replacement: "Rem",
            message: `Spell '${tok.text.slice(0, 3)}' as 'Rem'.`,
          };
          continue;
        } else {
          continue;
        }
        if (wanted !== tok.text) {
          yield {
            start: tok.start,
            end: tok.end,
            replacement: wanted,
            message: `Spell '${tok.text}' as '${wanted}'.`,
          };
        }
      }
    }
  }
}

export const KEYWORD_CASE_RULE: RuleDescriptor = {
  code: "keyword-case",
  summary: "Spell keywords the way the VBE does.",
  category: "casing",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [
    {
      name: "expand-endif",
      kind: "boolean",
      default: true,
      doc: "Write the one-word EndIf as End If, as the VBE does.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new KeywordCaseRuleImpl(this, settings, context);
  },
};

class IdentifierCaseRuleImpl extends Rule {
  *run(doc: Document): Iterable<Finding> {
    const tokens = doc.tokens;
    const decl = collectDeclarations(doc, this.context.moduleKind);
    const contextual = contextualKeywords(doc);
    const hosts = this.context.hosts;
    const builtins = Boolean(this.settings["builtins"]);
    let library: ReadonlyMap<string, string> = new Map();
    if (builtins) {
      library = this.settings["library"] === "all" ? libraryNames(hosts) : builtinNames(hosts);
    }
    const unify = this.settings["undeclared"] === "last";
    const moduleScope = this.settings["scope"] === "module";
    const respellMembers = this.settings["members"] === "respell";
    const loose: [number, string][] = [];

    for (const line of doc.lines) {
      if (
        line.kind === LineKind.BLANK ||
        line.kind === LineKind.COMMENT ||
        line.kind === LineKind.ATTRIBUTE
      ) {
        continue;
      }
      if (line.statements.some((s) => s.kind === StatementKind.DEFTYPE)) continue;

      for (let j = line.first; j < line.stop; j++) {
        const tok = tokens[j]!;
        if (contextual.has(j) || decl.pinned.has(j)) continue;
        const memberKeyword =
          tok.kind === TokenKind.KEYWORD && respellMembers && doc.isMemberName(j);
        if (tok.kind !== TokenKind.IDENTIFIER && !memberKeyword) continue;
        if (isGluedToUnknown(tokens, j)) continue;

        const nxt = doc.nextCode(j);
        const named =
          nxt !== null && tokens[nxt]!.kind === TokenKind.OPERATOR && tokens[nxt]!.text === ":=";
        const lower = tok.key;
        let wanted: string | null;
        let source: string;

        if ((named || doc.isMemberName(j)) && !respellMembers) {
          if (named || !builtins) continue;
          wanted = this.builtinMember(doc, j, lower);
          source = "as its library does";
        } else if (decl.members.has(j) && !moduleScope) {
          continue;
        } else if ((named || doc.isMemberName(j)) && !moduleScope) {
          [wanted, source] = this.memberSpelling(lower, decl, library, named);
        } else {
          [wanted, source] = this.spelling(lower, line.index, decl, library, moduleScope);
          if (wanted === "") continue;
          if (wanted === null && unify && !memberKeyword) {
            loose.push([j, lower]);
          }
        }
        if (wanted !== null && wanted !== "" && wanted !== tok.text && nameKey(wanted) === lower) {
          yield {
            start: tok.start,
            end: tok.end,
            replacement: wanted,
            message: `Spell '${tok.text}' ${source}: '${wanted}'.`,
          };
        }
      }
    }

    if (loose.length > 0) {
      const last = new Map<string, string>();
      for (const [j, lower] of loose) {
        last.set(lower, tokens[j]!.text);
      }
      for (const [j, lower] of loose) {
        const tok = tokens[j]!;
        const target = last.get(lower)!;
        if (tok.text !== target) {
          yield {
            start: tok.start,
            end: tok.end,
            replacement: target,
            message: `Spell '${tok.text}' as its last use does: '${target}'.`,
          };
        }
      }
    }
  }

  private spelling(
    lower: string,
    lineIndex: number,
    decl: Declarations,
    library: ReadonlyMap<string, string>,
    wide: boolean,
  ): [string | null, string] {
    const declared = wide ? (decl.anywhere.get(lower) ?? null) : decl.spelling(lower, lineIndex);
    if (declared !== null) {
      return [declared, "as declared"];
    }
    const project = wide ? this.context.projectDeclared : this.context.projectNames;
    if (project.has(lower)) {
      return [project.get(lower)!, "as the module that declares it does"];
    }
    return [library.get(lower) ?? null, "as its library does"];
  }

  private memberSpelling(
    lower: string,
    decl: Declarations,
    library: ReadonlyMap<string, string>,
    named: boolean,
  ): [string | null, string] {
    let declared = decl.memberNames.get(lower) ?? null;
    if (declared === null && named) {
      declared = decl.parameters.get(lower) ?? null;
    }
    if (declared !== null) {
      return [declared, "as declared"];
    }
    const project =
      this.context.projectMembers.get(lower) ?? this.context.projectNames.get(lower) ?? null;
    if (project !== null) {
      return [project, "as the module that declares it does"];
    }
    return [library.get(lower) ?? null, "as its library does"];
  }

  private builtinMember(doc: Document, j: number, lower: string): string | null {
    const dot = doc.prevCode(j);
    const obj = dot !== null ? doc.prevCode(dot) : null;
    if (
      obj === null ||
      (doc.tokens[obj]!.kind !== TokenKind.IDENTIFIER &&
        doc.tokens[obj]!.kind !== TokenKind.KEYWORD)
    ) {
      return null;
    }
    if (doc.isMemberName(obj)) return null;
    return memberNames(doc.tokens[obj]!.lower).get(lower) ?? null;
  }
}

export const IDENTIFIER_CASE_RULE: RuleDescriptor = {
  code: "identifier-case",
  summary: "Spell names the way they are declared.",
  category: "casing",
  defaultEnabled: true,
  fixable: true,
  vbeCanonical: true,
  lineCommitSafe: true,
  options: [
    {
      name: "builtins",
      kind: "boolean",
      default: true,
      doc: "Respell names from the VBA library and configured host libraries the way the library does.",
    },
    {
      name: "scope",
      kind: "choice",
      default: "procedure",
      choices: ["procedure", "module"],
      doc: "procedure scopes locals to their procedure; module spells names by their last declaration everywhere, as the VBE does.",
    },
    {
      name: "undeclared",
      kind: "choice",
      default: "keep",
      choices: ["keep", "last"],
      doc: "keep leaves undeclared names as written; last spells them all as their last occurrence.",
    },
    {
      name: "library",
      kind: "choice",
      default: "all",
      choices: ["all", "globals"],
      doc: "all uses every name the libraries define (including members); globals uses only unqualified library globals.",
    },
    {
      name: "members",
      kind: "choice",
      default: "respell",
      choices: ["respell", "keep"],
      doc: "respell spells member names and named arguments like other names; keep leaves them as written except Debug, Err, and libraries.",
    },
  ],
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule {
    return new IdentifierCaseRuleImpl(this, settings, context);
  },
};
