/*
 * MDX read for the editor: the names a text uses and what they are (dimension, hierarchy,
 * level, measure, set, function), what in it the cube does not have, and what is being typed
 * where - for squiggles, hovers, completion and signature help.
 *
 * Names are paths: [Sales].[Region].[Region].&[North].Children. The checks are the ones the
 * engine's own errors showed to be certain (2026-12-20):
 *   - [Measures].[X] must be a measure of the cube, or one the query defines (WITH MEMBER);
 *   - [Dimension].[X] must be a hierarchy of that dimension ("The hierarchy '[Regio]' was not
 *     found in the cube");
 *   - FROM names the cube, which for a workbook's Data Model is [Model].
 * Anything past a hierarchy (a level, a member, a key) is data, which only running finds.
 * A function the engine does not list is only a warning: VBA's are taken too (Left was; Format
 * was not), and the engine does not list them.
 */

import { MDX_AXES, MDX_KEYWORDS, lexMdx, significantMdx, type MdxToken } from "./mdxLexer.js";

export interface MdxLevelInfo {
  readonly name: string;
  readonly uniqueName: string;
}

export interface MdxHierarchyInfo {
  readonly dimension: string; // [Sales]
  readonly name: string;
  readonly uniqueName: string;
  readonly folder?: string | null;
  readonly levels: readonly MdxLevelInfo[];
}

export interface MdxDimensionInfo {
  readonly name: string;
  readonly uniqueName: string;
}

export interface MdxMeasureInfo {
  readonly name: string;
  readonly uniqueName: string;
  readonly visible: boolean;
  readonly group?: string | null;
  readonly folder?: string | null;
}

export interface MdxCubeInfo {
  readonly cube: string;
  readonly dimensions: readonly MdxDimensionInfo[];
  readonly hierarchies: readonly MdxHierarchyInfo[];
  readonly measures: readonly MdxMeasureInfo[];
}

/** One form of an MDX function, as the engine lists it (a name may have several). */
export interface MdxFunctionForm {
  readonly name: string;
  readonly description?: string | null;
  readonly group?: string | null;
  /** As the engine writes them: «Set»[, «Numeric Expression»]; "(none)" for none. */
  readonly parameters?: string | null;
  /** What a method or property is called on: «Member» for Member.Children. */
  readonly calledOn?: string | null;
}

export interface MdxCheckContext {
  /** The workbook's cube; null when not known yet (then no name is called missing). */
  readonly cube: MdxCubeInfo | null;
  /** The engine's functions by upper-case name, every form; null when not known yet. */
  readonly functions: ReadonlyMap<string, readonly MdxFunctionForm[]> | null;
  /** A query is SELECT statements; a set is one set expression. */
  readonly kind: "query" | "set";
  /** Names of sets known besides the text's own (the PivotTable's), in brackets. */
  readonly sets?: readonly string[];
}

export type MdxReferenceKind = "dimension" | "hierarchy" | "level" | "measure" | "member" | "set" | "cube" | "function" | "method" | "keyword" | "name";

export interface MdxReference {
  readonly kind: MdxReferenceKind;
  readonly start: number;
  readonly end: number;
  /** The path's parts up to and including this one, without brackets. */
  readonly path: readonly string[];
  readonly name: string;
}

export interface MdxProblem {
  readonly severity: "error" | "warning";
  readonly message: string;
  readonly start: number;
  readonly end: number;
}

export interface MdxCall {
  readonly name: string;
  readonly nameStart: number;
  readonly open: number;
  readonly close: number | null;
  readonly method: boolean;
  readonly argumentCount: number;
}

export interface MdxAnalysis {
  readonly tokens: readonly MdxToken[];
  readonly references: readonly MdxReference[];
  readonly problems: readonly MdxProblem[];
  readonly calls: readonly MdxCall[];
  /** Members the text defines (WITH MEMBER), as lower-case paths: measures.twice. */
  readonly definedMembers: ReadonlySet<string>;
  /** Sets the text defines (WITH SET), lower-case, without brackets. */
  readonly definedSets: ReadonlySet<string>;
}

/** One part of a path: a bracketed name, a bare word, or a key (&[..]). */
interface Part {
  readonly name: string;
  readonly start: number;
  readonly end: number;
  readonly bare: boolean;
  readonly key: boolean;
  /** A bare word followed by "(": a function or a method call. */
  readonly called: boolean;
}

interface Path {
  readonly parts: Part[];
  /** Whether a dot comes before the first part: the path continues a call's result. */
  readonly afterCall: boolean;
}

const lower = (s: string): string => s.toLowerCase();

/** The paths of a text, in order, from its significant tokens. */
function pathsOf(tokens: readonly MdxToken[]): Path[] {
  const paths: Path[] = [];
  let i = 0;
  while (i < tokens.length) {
    const t = tokens[i]!;
    const startsPart = t.kind === "bracket" || t.kind === "ident" || (t.kind === "amp" && tokens[i + 1]?.kind === "bracket");
    if (!startsPart) {
      i++;
      continue;
    }
    const afterCall = tokens[i - 1]?.kind === "dot";
    const parts: Part[] = [];
    while (i < tokens.length) {
      const cur = tokens[i]!;
      if (cur.kind === "amp" && tokens[i + 1]?.kind === "bracket") {
        const b = tokens[i + 1]!;
        parts.push({ name: b.value ?? "", start: cur.start, end: b.end, bare: false, key: true, called: false });
        i += 2;
      } else if (cur.kind === "bracket") {
        parts.push({ name: cur.value ?? "", start: cur.start, end: cur.end, bare: false, key: false, called: false });
        i++;
      } else if (cur.kind === "ident") {
        parts.push({ name: cur.text, start: cur.start, end: cur.end, bare: true, key: false, called: tokens[i + 1]?.kind === "open" });
        i++;
      } else {
        break;
      }
      if (tokens[i]?.kind === "dot" && (tokens[i + 1]?.kind === "bracket" || tokens[i + 1]?.kind === "ident" || tokens[i + 1]?.kind === "amp")) {
        i++;
        continue;
      }
      break;
    }
    paths.push({ parts, afterCall });
  }
  return paths;
}

export function analyzeMdx(text: string, context: MdxCheckContext): MdxAnalysis {
  const tokens = lexMdx(text);
  const sig = significantMdx(tokens);
  const problems: MdxProblem[] = [];
  const references: MdxReference[] = [];
  const calls: MdxCall[] = [];
  const definedMembers = new Set<string>();
  const definedSets = new Set<string>();
  const problem = (severity: MdxProblem["severity"], message: string, start: number, end: number): void => {
    problems.push({ severity, message, start, end: Math.max(end, start + 1) });
  };

  for (const t of tokens) {
    if (t.unterminated) {
      const what = t.kind === "bracket" ? "This name has no closing ]" : t.kind === "string" ? "This string has no closing quote" : "This comment has no closing */";
      problem("error", `${what}.`, t.start, t.end);
    }
    if (t.kind === "unknown") problem("error", `'${t.text}' has no meaning in MDX here.`, t.start, t.end);
  }

  // Parentheses and braces, and the calls they make.
  const stack: { token: MdxToken; call: { name: string; nameStart: number; method: boolean } | null; commas: number; sawArgument: boolean }[] = [];
  for (let i = 0; i < sig.length; i++) {
    const t = sig[i]!;
    if (t.kind === "open" || t.kind === "braceOpen") {
      const prev = sig[i - 1];
      const isCall = t.kind === "open" && prev?.kind === "ident" && (!MDX_KEYWORDS.has(prev.text.toUpperCase()) || prev.text.toUpperCase() === "AXIS");
      if (stack.length > 0) stack[stack.length - 1]!.sawArgument = true;
      stack.push({ token: t, call: isCall ? { name: prev!.text, nameStart: prev!.start, method: sig[i - 2]?.kind === "dot" } : null, commas: 0, sawArgument: false });
      continue;
    }
    if (t.kind === "close" || t.kind === "braceClose") {
      const want = t.kind === "close" ? "open" : "braceOpen";
      const top = stack[stack.length - 1];
      if (!top || top.token.kind !== want) {
        problem("error", `This ${t.text} closes nothing${top ? ` (${top.token.text} is still open)` : ""}.`, t.start, t.end);
        continue;
      }
      stack.pop();
      if (top.call) {
        calls.push({ ...top.call, open: top.token.start, close: t.start, argumentCount: top.sawArgument || top.commas > 0 ? top.commas + 1 : 0 });
      }
      if (stack.length > 0) stack[stack.length - 1]!.sawArgument = true;
      continue;
    }
    if (stack.length > 0) {
      if (t.kind === "comma") stack[stack.length - 1]!.commas++;
      else stack[stack.length - 1]!.sawArgument = true;
    }
  }
  for (const open of stack) {
    problem("error", `This ${open.token.text} is never closed.`, open.token.start, open.token.end);
    if (open.call) calls.push({ ...open.call, open: open.token.start, close: null, argumentCount: open.commas + 1 });
  }

  // What the text defines for itself: WITH MEMBER path AS, WITH SET name AS.
  for (let i = 0; i < sig.length; i++) {
    const word = sig[i]!.kind === "ident" ? sig[i]!.text.toUpperCase() : "";
    if (word !== "MEMBER" && word !== "SET") continue;
    const names: string[] = [];
    let k = i + 1;
    while (k < sig.length) {
      const cur = sig[k]!;
      if (cur.kind === "bracket") names.push(cur.value ?? "");
      else if (cur.kind === "ident" && cur.text.toUpperCase() !== "AS" && cur.text.toUpperCase() !== "CURRENTCUBE") names.push(cur.text);
      else if (cur.kind !== "dot" && cur.kind !== "amp" && !(cur.kind === "ident" && cur.text.toUpperCase() === "CURRENTCUBE")) break;
      k++;
    }
    if (names.length === 0) continue;
    if (word === "SET") definedSets.add(lower(names[names.length - 1]!));
    else definedMembers.add(names.map(lower).join("."));
  }

  const cube = context.cube;
  const dimensions = new Map((cube?.dimensions ?? []).map((one) => [lower(one.name), one]));
  const hierarchiesOf = new Map<string, MdxHierarchyInfo[]>();
  for (const h of cube?.hierarchies ?? []) {
    const dim = lower(stripBrackets(h.dimension));
    hierarchiesOf.set(dim, [...(hierarchiesOf.get(dim) ?? []), h]);
  }
  const measureNames = new Set((cube?.measures ?? []).map((one) => lower(one.name)));
  const knownSets = new Set([...(context.sets ?? []).map((one) => lower(stripBrackets(one))), ...definedSets]);
  const functions = context.functions && context.functions.size > 0 ? context.functions : null;

  let afterFrom = false;
  for (const path of pathsOf(sig)) {
    const first = path.parts[0]!;
    const upperFirst = first.name.toUpperCase();

    // A clause word, alone: a keyword.
    if (path.parts.length === 1 && first.bare && !path.afterCall && MDX_KEYWORDS.has(upperFirst)) {
      references.push({ kind: "keyword", start: first.start, end: first.end, path: [first.name], name: upperFirst });
      afterFrom = upperFirst === "FROM";
      continue;
    }

    // The cube, after FROM.
    if (afterFrom && path.parts.length === 1 && !path.afterCall) {
      afterFrom = false;
      references.push({ kind: "cube", start: first.start, end: first.end, path: [first.name], name: first.name });
      if (cube && lower(first.name) !== lower(cube.cube) && !first.name.startsWith("$")) {
        problem("error", `The Data Model's cube is [${cube.cube}]; there is no cube [${first.name}].`, first.start, first.end);
      }
      continue;
    }
    afterFrom = false;

    // Walk the parts: names until the first method or property, then calls on what they name.
    const names: string[] = [];
    let methods = path.afterCall;
    for (let p = 0; p < path.parts.length; p++) {
      const part = path.parts[p]!;
      const isFirst = p === 0 && !path.afterCall;
      if (part.bare && (methods || part.called || (!isFirst && isMethodName(part.name, functions)))) {
        // A function (first and called), or a method or property of what came before.
        const kind: MdxReferenceKind = isFirst ? "function" : "method";
        methods = !isFirst || methods;
        references.push({ kind, start: part.start, end: part.end, path: [...names, part.name], name: part.name });
        if (functions && !functions.has(part.name.toUpperCase()) && !MDX_KEYWORDS.has(part.name.toUpperCase())) {
          problem("warning", isFirst
            ? `${part.name} is not one of the engine's MDX functions. A VBA function (such as Left) may still run; others will not.`
            : `.${part.name} is not one of the engine's MDX methods or properties.`, part.start, part.end);
        }
        if (isFirst) methods = true;
        continue;
      }
      names.push(part.name);
      const kind = classify(names, part, p === 0 && !path.afterCall);
      references.push({ kind, start: part.start, end: part.end, path: [...names], name: part.name });
    }

    function classify(sofar: readonly string[], part: Part, isFirst: boolean): MdxReferenceKind {
      const head = lower(sofar[0]!);
      if (sofar.length === 1) {
        if (head === "measures") return "dimension";
        if (dimensions.has(head)) return "dimension";
        if (knownSets.has(head)) return "set";
        if (isFirst && cube && path.parts.length > 1 && !part.key && !(cube.hierarchies.some((h) => lower(h.name) === head))) {
          problem("warning", `[${part.name}] is not a dimension of the cube.`, part.start, part.end);
        }
        return cube?.hierarchies.some((h) => lower(h.name) === head) ? "hierarchy" : "name";
      }
      if (head === "measures") {
        if (sofar.length === 2) {
          const known = measureNames.has(lower(part.name)) || definedMembers.has(`measures.${lower(part.name)}`);
          if (cube && !known && !part.key) {
            problem("error", `The cube has no measure [${part.name}].`, part.start, part.end);
          }
          return "measure";
        }
        return "member";
      }
      if (dimensions.has(head)) {
        if (sofar.length === 2) {
          const own = hierarchiesOf.get(head) ?? [];
          if (own.some((h) => lower(h.name) === lower(part.name))) return "hierarchy";
          if (definedMembers.has(sofar.map(lower).join("."))) return "member";
          if (cube && !part.key) {
            problem("error", `The dimension [${sofar[0]}] has no hierarchy [${part.name}]${own.length ? `; it has ${own.map((h) => `[${h.name}]`).join(", ")}` : ""}.`, part.start, part.end);
          }
          return "member";
        }
        if (sofar.length === 3) {
          const hierarchy = (hierarchiesOf.get(head) ?? []).find((h) => lower(h.name) === lower(sofar[1]!));
          if (hierarchy?.levels.some((l) => lower(l.name) === lower(part.name))) return "level";
        }
        return "member";
      }
      return "member";
    }
  }

  if (context.kind === "set") {
    for (const ref of references) {
      if (ref.kind === "keyword" && (ref.name === "SELECT" || ref.name === "FROM" || ref.name === "WHERE" || ref.name === "WITH")) {
        problem("error", `A set's formula is one set expression; ${ref.name} belongs in a query.`, ref.start, ref.end);
      }
    }
  }

  return { tokens, references, problems, calls, definedMembers, definedSets };
}

function isMethodName(name: string, functions: ReadonlyMap<string, readonly MdxFunctionForm[]> | null): boolean {
  const forms = functions?.get(name.toUpperCase());
  return forms !== undefined && forms.some((one) => !!one.calledOn);
}

function stripBrackets(name: string): string {
  return name.length > 1 && name.startsWith("[") && name.endsWith("]") ? name.slice(1, -1).replace(/]]/g, "]") : name;
}

/** The reference at an offset, for hovers. */
export function mdxReferenceAt(analysis: MdxAnalysis, offset: number): MdxReference | undefined {
  return analysis.references.find((one) => offset >= one.start && offset <= one.end);
}

export type MdxCompletionKind = "name" | "bracket" | "member" | "none";

export interface MdxCompletionContext {
  readonly kind: MdxCompletionKind;
  /** What has been typed of the name so far. */
  readonly prefix: string;
  readonly replaceStart: number;
  readonly replaceEnd: number;
  /** The names before the one being typed, in a path: [Sales].[Re -> Sales. */
  readonly path: readonly string[];
  /** Whether something called comes before (a method's result): its members are methods only. */
  readonly afterCall: boolean;
}

/** What is being typed at an offset: a bare word, a [name] (maybe after a path), the part after a dot, or nothing completion helps with. */
export function mdxCompletionContextAt(text: string, offset: number): MdxCompletionContext {
  const tokens = lexMdx(text);
  const none = { kind: "none" as const, prefix: "", replaceStart: offset, replaceEnd: offset, path: [], afterCall: false };
  const lineComment = (one: MdxToken): boolean => one.kind === "comment" && !one.text.startsWith("/*");
  const at = tokens.find((one) => offset > one.start && (offset < one.end || (offset === one.end && (one.unterminated || one.kind === "ident" || lineComment(one)))));
  if (at && (at.kind === "string" || at.kind === "comment" || at.kind === "number")) return none;

  const sig = significantMdx(tokens);
  // The path before a token: walk back over dot-joined parts.
  const pathBefore = (index: number): { path: string[]; afterCall: boolean } => {
    const parts: string[] = [];
    let k = index;
    let afterCall = false;
    while (k > 0 && sig[k - 1]?.kind === "dot") {
      const before = sig[k - 2];
      if (!before) break;
      if (before.kind === "bracket") {
        parts.unshift(before.value ?? "");
        k -= 2;
        if (sig[k - 1]?.kind === "amp") k--;
      } else if (before.kind === "ident") {
        parts.unshift(before.text);
        k -= 2;
      } else if (before.kind === "close") {
        afterCall = true;
        break;
      } else {
        break;
      }
    }
    return { path: parts, afterCall };
  };

  if (at && at.kind === "bracket") {
    const index = sig.indexOf(at);
    const { path, afterCall } = pathBefore(index);
    const start = path.length > 0 ? firstStartOfPath(sig, index) : at.start;
    return {
      kind: path.length > 0 || afterCall ? "member" : "bracket",
      prefix: text.slice(at.start + 1, offset),
      replaceStart: path.length > 0 ? at.start : start,
      replaceEnd: at.unterminated ? offset : at.end,
      path,
      afterCall,
    };
  }
  if (at && at.kind === "ident") {
    const index = sig.indexOf(at);
    const { path, afterCall } = pathBefore(index);
    return {
      kind: path.length > 0 || afterCall ? "member" : "name",
      prefix: text.slice(at.start, offset),
      replaceStart: at.start,
      replaceEnd: at.end,
      path,
      afterCall,
    };
  }
  // Right after a dot: the next part of the path.
  const before = [...sig].reverse().find((one) => one.end <= offset);
  if (before?.kind === "dot" && before.end === offset) {
    const index = sig.indexOf(before) + 1;
    const { path, afterCall } = pathBefore(index);
    return { kind: "member", prefix: "", replaceStart: offset, replaceEnd: offset, path, afterCall };
  }
  return { kind: "name", prefix: "", replaceStart: offset, replaceEnd: offset, path: [], afterCall: false };
}

function firstStartOfPath(sig: readonly MdxToken[], index: number): number {
  let k = index;
  while (k > 1 && sig[k - 1]?.kind === "dot" && (sig[k - 2]?.kind === "bracket" || sig[k - 2]?.kind === "ident")) {
    k -= 2;
    if (sig[k - 1]?.kind === "amp") k--;
  }
  return sig[k]!.start;
}

/** The call an offset is inside, and which of its arguments: for signature help. */
export function mdxCallAt(text: string, offset: number): { name: string; argument: number; method: boolean } | null {
  const sig = significantMdx(lexMdx(text)).filter((one) => one.start < offset);
  let depth = 0;
  let argument = 0;
  for (let i = sig.length - 1; i >= 0; i--) {
    const t = sig[i]!;
    if (t.kind === "close" || t.kind === "braceClose") depth++;
    else if (t.kind === "open" || t.kind === "braceOpen") {
      if (depth === 0) {
        if (t.kind === "braceOpen") return null;
        const name = sig[i - 1];
        if (name?.kind !== "ident") return null;
        return { name: name.text, argument, method: sig[i - 2]?.kind === "dot" };
      }
      depth--;
    } else if (t.kind === "comma" && depth === 0) argument++;
  }
  return null;
}

/** A form's parameters, as the «» names in its list: «Set»[, «Count»] gives Set and Count. */
export function mdxParametersOf(form: MdxFunctionForm): string[] {
  const list = form.parameters ?? "";
  if (!list || list === "(none)") return [];
  const names: string[] = [];
  const pattern = /[«<]([^»>]+)[»>]/g;
  for (let m = pattern.exec(list); m; m = pattern.exec(list)) names.push(m[1]!.trim());
  return names;
}

/** A form as it is written: CROSSJOIN(«Set1», «Set2») or «Member».CHILDREN. */
export function mdxSignatureText(form: MdxFunctionForm): string {
  const list = !form.parameters || form.parameters === "(none)" ? "" : form.parameters;
  if (form.calledOn) return `${form.calledOn}.${form.name}${list ? `(${list})` : ""}`;
  return `${form.name}(${list})`;
}

/** Whether a token is a word that places an axis (COLUMNS, ROWS...). */
export function isMdxAxis(word: string): boolean {
  return MDX_AXES.has(word.toUpperCase());
}
