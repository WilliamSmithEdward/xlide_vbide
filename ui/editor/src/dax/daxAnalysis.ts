/*
 * What a piece of DAX says, read against the workbook's Data Model: every name in it, what each
 * names (a function, a table, a column, a measure, a variable), and the problems a reader can see
 * without running it.
 *
 * Those checks matter more here than in DAX Studio. Excel's Data Model refuses a bad query with a
 * code and no text, and takes a measure that names a column it does not have without a word - so
 * a name that is not in the model is found here, with a place, or not at all.
 */

import { DAX_KEYWORDS, lexDax, significant, type DaxToken } from "./daxLexer.js";

export interface DaxColumnInfo {
  readonly name: string;
  readonly dataType: string;
}

export interface DaxTableInfo {
  readonly name: string;
  readonly rows?: number | null;
  readonly columns: readonly DaxColumnInfo[];
}

export interface DaxMeasureInfo {
  readonly name: string;
  readonly table: string;
  readonly formula: string;
  readonly description?: string | null;
  readonly format?: string | null;
}

export interface DaxModelInfo {
  readonly tables: readonly DaxTableInfo[];
  readonly measures: readonly DaxMeasureInfo[];
}

export interface DaxParameterInfo {
  readonly name: string;
  readonly description?: string | null;
  readonly optional: boolean;
  readonly repeatable: boolean;
}

export interface DaxFunctionInfo {
  readonly name: string;
  readonly description?: string | null;
  readonly group?: string | null;
  readonly parameters: readonly DaxParameterInfo[];
}

/** What a text is checked against. */
export interface DaxCheckContext {
  /** The workbook's model; null when it is not known yet (no name is then called missing). */
  readonly model: DaxModelInfo | null;
  /** The engine's functions by upper-case name; null or empty when not known yet. */
  readonly functions: ReadonlyMap<string, DaxFunctionInfo> | null;
  /** A measure's formula is one expression; a query is EVALUATE statements. */
  readonly kind: "measure" | "query";
  /** The measure being edited, which may not name itself. */
  readonly self?: string | null;
}

export type DaxReferenceKind = "function" | "keyword" | "table" | "column" | "measure" | "variable" | "name";

export interface DaxReference {
  readonly kind: DaxReferenceKind;
  readonly name: string;
  /** For a column (or measure) written with its table: Sales[Amount]. */
  readonly table?: string;
  readonly start: number;
  readonly end: number;
}

export interface DaxProblem {
  readonly severity: "error" | "warning";
  readonly message: string;
  readonly start: number;
  readonly end: number;
}

/** A function call: where its name and parentheses are, and its arguments' commas. */
export interface DaxCall {
  readonly name: string;
  readonly nameStart: number;
  readonly open: number;
  readonly close: number | null;
  readonly commas: readonly number[];
  readonly argumentCount: number;
}

export interface DaxAnalysis {
  readonly tokens: readonly DaxToken[];
  readonly references: readonly DaxReference[];
  readonly problems: readonly DaxProblem[];
  readonly calls: readonly DaxCall[];
  /** Variables declared with VAR, by upper-case name. */
  readonly variables: ReadonlyMap<string, number>;
  /** Measures, columns and tables a query defines for itself (DEFINE MEASURE / COLUMN / TABLE). */
  readonly definedMeasures: ReadonlySet<string>;
  readonly definedColumns: ReadonlySet<string>;
  readonly definedTables: ReadonlySet<string>;
}

const upper = (name: string): string => name.toUpperCase();

interface Frame {
  readonly kind: "call" | "paren" | "brace";
  readonly name: string | null;
  readonly nameStart: number;
  readonly open: number;
  readonly commas: number[];
  sawArgument: boolean;
}

/** Reads a text: its names, its calls, and (with a model) what in it the model does not have. */
export function analyzeDax(text: string, context: DaxCheckContext): DaxAnalysis {
  const tokens = lexDax(text);
  const sig = significant(tokens);
  const references: DaxReference[] = [];
  const problems: DaxProblem[] = [];
  const calls: DaxCall[] = [];
  const variables = new Map<string, number>();
  const definedMeasures = new Set<string>();
  const definedColumns = new Set<string>();
  const definedTables = new Set<string>();
  const stringNames = new Set<string>();
  const functions = context.functions && context.functions.size > 0 ? context.functions : null;

  const problem = (message: string, start: number, end: number, severity: "error" | "warning" = "error"): void => {
    problems.push({ severity, message, start, end: Math.max(end, start + 1) });
  };

  for (const token of tokens) {
    if (token.unterminated) {
      const what = token.kind === "string" ? "This text has no closing \""
        : token.kind === "quoted" ? "This table name has no closing '"
        : token.kind === "bracket" ? "This name has no closing ]"
        : "This comment has no closing */";
      problem(what, token.start, token.end);
    } else if (token.kind === "unknown") {
      problem(`DAX has no '${token.text}' here`, token.start, token.end);
    } else if (token.kind === "string") {
      stringNames.add(upper(token.value ?? ""));
    }
  }

  // Declarations first, so a name used before its line (in a DEFINE block) still counts.
  for (let k = 0; k < sig.length; k++) {
    const t = sig[k]!;
    if (t.kind !== "ident") continue;
    const word = upper(t.text);
    const next = sig[k + 1];
    if (word === "VAR" && next?.kind === "ident") {
      variables.set(upper(next.text), next.start);
    } else if ((word === "MEASURE" || word === "COLUMN") && next && (next.kind === "ident" || next.kind === "quoted") && sig[k + 2]?.kind === "bracket") {
      (word === "MEASURE" ? definedMeasures : definedColumns).add(upper(sig[k + 2]!.value ?? ""));
    } else if (word === "TABLE" && next && (next.kind === "ident" || next.kind === "quoted") && sig[k + 2]?.text === "=") {
      definedTables.add(upper(next.kind === "quoted" ? next.value ?? "" : next.text));
    }
  }

  const frames: Frame[] = [];
  const top = (): Frame | undefined => frames[frames.length - 1];
  const markArgument = (): void => {
    const frame = top();
    if (frame) frame.sawArgument = true;
  };

  for (let k = 0; k < sig.length; k++) {
    const t = sig[k]!;
    const next = sig[k + 1];

    switch (t.kind) {
      case "ident": {
        markArgument();
        const word = upper(t.text);
        if (next?.kind === "open" && (functions?.has(word) || !DAX_KEYWORDS.has(word) || word === "TRUE" || word === "FALSE" || word === "NOT")) {
          references.push({ kind: "function", name: t.text, start: t.start, end: t.end });
          frames.push({ kind: "call", name: t.text, nameStart: t.start, open: next.start, commas: [], sawArgument: false });
          k++;
          break;
        }
        if (DAX_KEYWORDS.has(word)) {
          references.push({ kind: "keyword", name: t.text, start: t.start, end: t.end });
          if (word === "VAR" && next?.kind === "ident") {
            references.push({ kind: "variable", name: next.text, start: next.start, end: next.end });
            k++;
          }
          break;
        }
        if (next?.kind === "bracket" && next.start === t.end) {
          references.push({ kind: "table", name: t.text, start: t.start, end: t.end });
          references.push({ kind: "column", name: next.value ?? "", table: t.text, start: next.start, end: next.end });
          k++;
          break;
        }
        if (variables.has(word)) {
          references.push({ kind: "variable", name: t.text, start: t.start, end: t.end });
          break;
        }
        references.push({ kind: "name", name: t.text, start: t.start, end: t.end });
        break;
      }
      case "quoted": {
        markArgument();
        const name = t.value ?? "";
        references.push({ kind: "table", name, start: t.start, end: t.end });
        if (next?.kind === "bracket" && next.start === t.end) {
          references.push({ kind: "column", name: next.value ?? "", table: name, start: next.start, end: next.end });
          k++;
        }
        break;
      }
      case "bracket":
        markArgument();
        references.push({ kind: "measure", name: t.value ?? "", start: t.start, end: t.end });
        break;
      case "open":
        markArgument();
        frames.push({ kind: "paren", name: null, nameStart: t.start, open: t.start, commas: [], sawArgument: false });
        break;
      case "braceOpen":
        markArgument();
        frames.push({ kind: "brace", name: null, nameStart: t.start, open: t.start, commas: [], sawArgument: false });
        break;
      case "close":
      case "braceClose": {
        const frame = frames.pop();
        const wanted = t.kind === "close" ? ["call", "paren"] : ["brace"];
        if (!frame) {
          problem(t.kind === "close" ? "This ) closes nothing" : "This } closes nothing", t.start, t.end);
          break;
        }
        if (!wanted.includes(frame.kind)) {
          problem(frame.kind === "brace" ? "A { is still open here; close it with }" : "A ( is still open here; close it with )", t.start, t.end);
        }
        if (frame.kind === "call" && frame.name) {
          calls.push({
            name: frame.name,
            nameStart: frame.nameStart,
            open: frame.open,
            close: t.start,
            commas: frame.commas,
            argumentCount: frame.commas.length > 0 ? frame.commas.length + 1 : frame.sawArgument ? 1 : 0,
          });
        }
        break;
      }
      case "comma": {
        const frame = top();
        if (frame) {
          frame.commas.push(t.start);
        } else if (context.kind === "measure") {
          problem("A comma belongs between a function's arguments", t.start, t.end);
        }
        break;
      }
      default:
        markArgument();
        break;
    }
  }

  for (const frame of frames) {
    problem(frame.kind === "brace" ? "This { is never closed" : "This ( is never closed", frame.open, frame.open + 1);
    if (frame.kind === "call" && frame.name) {
      calls.push({ name: frame.name, nameStart: frame.nameStart, open: frame.open, close: null, commas: frame.commas, argumentCount: frame.commas.length + (frame.sawArgument ? 1 : 0) });
    }
  }

  if (context.kind === "measure") {
    const first = sig[0];
    if (first?.kind === "ident" && ["EVALUATE", "DEFINE"].includes(upper(first.text))) {
      problem(`A measure is one expression; ${upper(first.text)} belongs in a DAX query`, first.start, first.end);
    }
  }

  checkNames(references, calls, context, functions, { variables, definedMeasures, definedColumns, definedTables, stringNames }, problem);

  return { tokens, references, problems, calls, variables, definedMeasures, definedColumns, definedTables };
}

interface Declared {
  readonly variables: ReadonlyMap<string, number>;
  readonly definedMeasures: ReadonlySet<string>;
  readonly definedColumns: ReadonlySet<string>;
  readonly definedTables: ReadonlySet<string>;
  readonly stringNames: ReadonlySet<string>;
}

function checkNames(
  references: readonly DaxReference[],
  calls: readonly DaxCall[],
  context: DaxCheckContext,
  functions: ReadonlyMap<string, DaxFunctionInfo> | null,
  declared: Declared,
  problem: (message: string, start: number, end: number, severity?: "error" | "warning") => void,
): void {
  if (functions) {
    for (const ref of references) {
      if (ref.kind === "function" && !functions.has(upper(ref.name)) && !["TRUE", "FALSE", "NOT"].includes(upper(ref.name))) {
        problem(`Excel's Data Model has no function ${upper(ref.name)}`, ref.start, ref.end);
      }
    }
    for (const call of calls) {
      const fn = functions.get(upper(call.name));
      if (!fn || fn.parameters.length === 0) continue;
      const required = fn.parameters.filter((one) => !one.optional).length;
      const most = fn.parameters.some((one) => one.repeatable) ? Number.POSITIVE_INFINITY : fn.parameters.length;
      const end = call.close ?? call.open;
      if (call.close !== null && call.argumentCount < required) {
        problem(`${upper(call.name)} needs ${required === 1 ? "an argument" : `at least ${required} arguments`} (${fn.parameters.filter((one) => !one.optional).map((one) => one.name).join(", ")}); it has ${call.argumentCount}`, call.nameStart, end + 1);
      } else if (call.argumentCount > most) {
        problem(`${upper(call.name)} takes at most ${most} argument${most === 1 ? "" : "s"}; it has ${call.argumentCount}`, call.nameStart, end + 1);
      }
    }
  }

  const model = context.model;
  if (!model) return;

  const tables = new Map(model.tables.map((one) => [upper(one.name), one]));
  const measures = new Map(model.measures.map((one) => [upper(one.name), one]));
  const anyColumn = new Set(model.tables.flatMap((one) => one.columns.map((col) => upper(col.name))));
  const self = context.self ? upper(context.self) : null;

  for (const ref of references) {
    const key = upper(ref.name);
    switch (ref.kind) {
      case "name":
        if (!tables.has(key) && !declared.definedTables.has(key) && !declared.variables.has(key)) {
          problem(`'${ref.name}' is not a table, a variable or a function in this model`, ref.start, ref.end);
        }
        break;
      case "table":
        if (!tables.has(key) && !declared.definedTables.has(key) && !declared.variables.has(key)) {
          problem(`The model has no table '${ref.name}'`, ref.start, ref.end);
        }
        break;
      case "column": {
        const table = tables.get(upper(ref.table ?? ""));
        if (!table) break; // the table is the problem, said once
        const has = table.columns.some((one) => upper(one.name) === key)
          || measures.has(key) || declared.definedColumns.has(key) || declared.definedMeasures.has(key);
        if (!has) {
          problem(`Table '${table.name}' has no column [${ref.name}]`, ref.start, ref.end);
        } else if (self && key === self) {
          problem(`[${ref.name}] cannot use itself`, ref.start, ref.end);
        }
        break;
      }
      case "measure":
        if (self && key === self) {
          problem(`[${ref.name}] cannot use itself`, ref.start, ref.end);
        } else if (!measures.has(key) && !anyColumn.has(key) && !declared.definedMeasures.has(key)
          && !declared.definedColumns.has(key) && !declared.stringNames.has(key)) {
          problem(`No measure or column is called [${ref.name}]`, ref.start, ref.end);
        }
        break;
      default:
        break;
    }
  }
}

/** The name at an offset, for hover and go-to. */
export function referenceAt(analysis: DaxAnalysis, offset: number): DaxReference | undefined {
  return analysis.references.find((one) => offset >= one.start && offset < one.end)
    ?? analysis.references.find((one) => offset === one.end && one.kind !== "keyword");
}

export type DaxCompletionKind = "name" | "bracket" | "quoted" | "none";

export interface DaxCompletionContext {
  readonly kind: DaxCompletionKind;
  /** What has been typed of the name so far. */
  readonly prefix: string;
  /** The text a chosen suggestion replaces. */
  readonly replaceStart: number;
  readonly replaceEnd: number;
  /** In a bracket right after a table: that table, so its columns come first. */
  readonly table?: string;
}

/** What is being typed at an offset: a bare name, a [name], a 'table', or nothing completion helps with. */
export function completionContextAt(text: string, offset: number): DaxCompletionContext {
  const tokens = lexDax(text);
  // A line comment runs to its line's end, so a caret at its end is still in it.
  const lineComment = (one: DaxToken): boolean => one.kind === "comment" && !one.text.startsWith("/*");
  const at = tokens.find((one) => offset > one.start && (offset < one.end || (offset === one.end && (one.unterminated || one.kind === "ident" || lineComment(one)))));
  if (at) {
    if (at.kind === "string" || at.kind === "comment" || at.kind === "number") {
      return { kind: "none", prefix: "", replaceStart: offset, replaceEnd: offset };
    }
    if (at.kind === "bracket" || at.kind === "quoted") {
      const index = tokens.indexOf(at);
      const before = index > 0 ? tokens[index - 1] : undefined;
      const table = at.kind === "bracket" && before && before.end === at.start
        ? (before.kind === "quoted" ? before.value : before.kind === "ident" ? before.text : undefined)
        : undefined;
      return {
        kind: at.kind,
        prefix: text.slice(at.start + 1, offset),
        replaceStart: table !== undefined && before ? before.start : at.start,
        replaceEnd: at.unterminated ? offset : at.end,
        ...(table !== undefined ? { table } : {}),
      };
    }
    if (at.kind === "ident") {
      return { kind: "name", prefix: text.slice(at.start, offset), replaceStart: at.start, replaceEnd: at.end };
    }
  }
  return { kind: "name", prefix: "", replaceStart: offset, replaceEnd: offset };
}

/** The call an offset is inside, and which of its arguments: for signature help. */
export function callAt(text: string, offset: number): { name: string; argument: number; open: number } | null {
  const sig = significant(lexDax(text)).filter((one) => one.start < offset);
  const stack: { name: string | null; commas: number; open: number }[] = [];
  for (let k = 0; k < sig.length; k++) {
    const t = sig[k]!;
    if (t.kind === "ident" && sig[k + 1]?.kind === "open") {
      stack.push({ name: t.text, commas: 0, open: sig[k + 1]!.start });
      k++;
    } else if (t.kind === "open" || t.kind === "braceOpen") {
      stack.push({ name: null, commas: 0, open: t.start });
    } else if (t.kind === "close" || t.kind === "braceClose") {
      stack.pop();
    } else if (t.kind === "comma" && stack.length > 0) {
      stack[stack.length - 1]!.commas++;
    }
  }
  const frame = stack[stack.length - 1];
  return frame?.name ? { name: frame.name, argument: frame.commas, open: frame.open } : null;
}

/** The parameter a call's nth argument fills, repeating parameters repeating. */
export function parameterIndexFor(fn: DaxFunctionInfo, argument: number): number {
  const params = fn.parameters;
  if (params.length === 0) return -1;
  if (argument < params.length) return argument;
  const firstRepeat = params.findIndex((one) => one.repeatable);
  if (firstRepeat < 0) return params.length - 1;
  const lastRepeat = params.reduce((last, one, i) => (one.repeatable ? i : last), firstRepeat);
  const group = lastRepeat - firstRepeat + 1;
  return firstRepeat + ((argument - firstRepeat) % group);
}

/** A function's signature as DAX's documentation writes it: CALCULATE(Expression[, Filter[, ...]]). */
export function signatureText(fn: DaxFunctionInfo): string {
  const parts = fn.parameters.map((one) => (one.repeatable ? `${one.name}, ...` : one.name));
  let text = "";
  fn.parameters.forEach((one, i) => {
    const part = parts[i]!;
    const sep = i === 0 ? "" : ", ";
    text += one.optional ? `[${sep}${part}` : `${sep}${part}`;
  });
  const opened = fn.parameters.filter((one) => one.optional).length;
  return `${upper(fn.name)}(${text}${"]".repeat(opened)})`;
}
