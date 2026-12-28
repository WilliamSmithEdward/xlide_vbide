/*
 * Block structure analysis: per-line nesting levels, balanced vs spliced #If directives,
 * and broken-region isolation.
 * Ported from pyPrettyVBA (src/pyprettyvba/structure.py).
 */

import { Document, LineKind, StatementKind } from "./document.js";

interface BlockFrame {
  readonly kind: string;
  readonly weight: number;
  readonly line: number;
}

interface CcFrame {
  readonly line: number;
  readonly snapshot: BlockFrame[];
  readonly level: number;
  firstArmEnd: BlockFrame[] | null;
  balanced: boolean;
  readonly lines: number[];
}

export class Structure {
  readonly levels: number[] = [];
  readonly broken: [number, number][] = [];
  readonly problems: [number, string][] = [];
  readonly procedures: [number, number][] = [];
  readonly balancedDirectives = new Set<number>();
  readonly splicedDirectives: number[][] = [];

  isBroken(lineIndex: number): boolean {
    for (const [first, last] of this.broken) {
      if (first <= lineIndex && lineIndex <= last) return true;
    }
    return false;
  }
}

const OPENER_KIND: Partial<Record<StatementKind, string>> = {
  [StatementKind.IF_BLOCK]: "if",
  [StatementKind.SELECT]: "select",
  [StatementKind.FOR]: "for",
  [StatementKind.DO]: "do",
  [StatementKind.WHILE]: "while",
  [StatementKind.WITH]: "with",
  [StatementKind.TYPE_START]: "type",
  [StatementKind.ENUM_START]: "enum",
};

const CLOSER_KIND: Partial<Record<StatementKind, string>> = {
  [StatementKind.END_IF]: "if",
  [StatementKind.END_SELECT]: "select",
  [StatementKind.NEXT]: "for",
  [StatementKind.LOOP]: "do",
  [StatementKind.WEND]: "while",
  [StatementKind.END_WITH]: "with",
  [StatementKind.TYPE_END]: "type",
  [StatementKind.ENUM_END]: "enum",
};

const CLOSER_TEXT: Record<string, string> = {
  if: "End If",
  select: "End Select",
  case: "End Select",
  for: "Next",
  do: "Loop",
  while: "Wend",
  with: "End With",
  type: "End Type",
  enum: "End Enum",
  proc: "End Sub, End Function or End Property",
};

function copyStack(stack: readonly BlockFrame[]): BlockFrame[] {
  return stack.map((b) => ({ kind: b.kind, weight: b.weight, line: b.line }));
}

function sameStack(a: readonly BlockFrame[], b: readonly BlockFrame[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) {
    if (a[i]!.kind !== b[i]!.kind || a[i]!.line !== b[i]!.line) return false;
  }
  return true;
}

class Walker {
  stack: BlockFrame[] = [];
  cc: CcFrame[] = [];
  ccWeight = 0;
  ccWeights: number[] = [];
  readonly balancedCc = new Set<number>();
  readonly result = new Structure();
  regionStart = 0;
  regionBroken = false;
  procStart: number | null = null;

  constructor(
    readonly doc: Document,
    readonly weights: Readonly<Record<string, number>>,
    readonly weightedCc: ReadonlySet<number>,
  ) {}

  level(): number {
    let sum = this.ccWeight;
    for (const block of this.stack) sum += block.weight;
    return sum;
  }

  push(kind: string, line: number): void {
    this.stack.push({ kind, weight: this.weights[kind] ?? 1, line });
  }

  problem(line: number, message: string): void {
    this.result.problems.push([line, message]);
    this.regionBroken = true;
  }

  unclosed(block: BlockFrame): void {
    this.problem(
      block.line,
      `This block is never closed: expected ${CLOSER_TEXT[block.kind] ?? block.kind}.`,
    );
  }

  closeRegion(lastLine: number): void {
    if (this.regionBroken && lastLine >= this.regionStart) {
      this.result.broken.push([this.regionStart, lastLine]);
    }
    this.regionBroken = false;
  }

  procFloor(): number {
    for (let i = this.stack.length - 1; i >= 0; i--) {
      if (this.stack[i]!.kind === "proc") return i;
    }
    return -1;
  }

  find(kind: string): number {
    const lowest = kind === "proc" ? 0 : this.procFloor() + 1;
    for (let i = this.stack.length - 1; i >= lowest; i--) {
      if (this.stack[i]!.kind === kind) return i;
    }
    return -1;
  }

  walk(): Structure {
    const levels = this.result.levels;
    for (const line of this.doc.lines) {
      if (line.kind === LineKind.DIRECTIVE && line.statements.length > 0) {
        levels.push(this.directive(line.index, line.statements[0]!.kind));
      } else if (line.kind === LineKind.CODE) {
        levels.push(this.code(line.index));
      } else {
        levels.push(this.level());
      }
    }
    const last = this.doc.lines.length - 1;
    if (this.stack.length > 0) {
      this.unclosed(this.stack[this.stack.length - 1]!);
    }
    if (this.procStart !== null) {
      this.result.procedures.push([this.procStart, last]);
    }
    this.closeRegion(last);
    return this.result;
  }

  directive(index: number, kind: StatementKind): number {
    if (kind === StatementKind.CC_IF) {
      const level = this.level();
      this.cc.push({
        line: index,
        snapshot: copyStack(this.stack),
        level,
        firstArmEnd: null,
        balanced: true,
        lines: [index],
      });
      this.ccWeights.push(this.ccWeight);
      if (this.weightedCc.has(index)) {
        this.ccWeight += 1;
      }
      return level;
    }
    if (kind === StatementKind.CC_ELSEIF || kind === StatementKind.CC_ELSE) {
      if (this.cc.length === 0) return this.level();
      const frame = this.cc[this.cc.length - 1]!;
      frame.lines.push(index);
      if (!sameStack(this.stack, frame.snapshot)) {
        frame.balanced = false;
      }
      if (frame.firstArmEnd === null) {
        frame.firstArmEnd = copyStack(this.stack);
      }
      this.stack = copyStack(frame.snapshot);
      return frame.level;
    }
    if (kind === StatementKind.CC_END_IF) {
      if (this.cc.length === 0) return this.level();
      const frame = this.cc.pop()!;
      frame.lines.push(index);
      if (!sameStack(this.stack, frame.snapshot)) {
        frame.balanced = false;
      }
      if (frame.firstArmEnd !== null) {
        this.stack = frame.firstArmEnd;
      }
      this.ccWeight = this.ccWeights.pop() ?? 0;
      if (frame.balanced) {
        this.balancedCc.add(frame.line);
        for (const ln of frame.lines) this.result.balancedDirectives.add(ln);
      } else {
        this.result.splicedDirectives.push([...frame.lines]);
      }
      return frame.level;
    }
    return this.level();
  }

  code(index: number): number {
    const line = this.doc.lines[index]!;
    let lineLevel: number | null = null;
    for (let position = 0; position < line.statements.length; position++) {
      const statement = line.statements[position]!;
      const kind = statement.kind;
      const first = position === 0;
      let before = this.level();
      if (kind === StatementKind.PROC_START) {
        this.startProcedure(index);
        before = this.level();
        this.push("proc", index);
      } else if (kind === StatementKind.PROC_END) {
        this.endProcedure(index);
        before = this.level();
      } else if (CLOSER_KIND[kind] !== undefined) {
        const count = kind === StatementKind.NEXT ? statement.count : 1;
        for (let c = 0; c < count; c++) {
          this.close(CLOSER_KIND[kind]!, index);
        }
        before = this.level();
      } else if (kind === StatementKind.ELSEIF || kind === StatementKind.ELSE) {
        const at = this.find("if");
        if (at < 0) {
          this.problem(index, "This Else or ElseIf has no block If.");
        } else {
          if (at !== this.stack.length - 1) {
            this.unclosed(this.stack[this.stack.length - 1]!);
            this.stack = this.stack.slice(0, at + 1);
          }
          before = this.level() - this.stack[at]!.weight;
        }
      } else if (kind === StatementKind.CASE) {
        const at = this.find("select");
        if (at < 0) {
          this.problem(index, "This Case has no Select Case.");
        } else {
          const above = this.stack.slice(at + 1);
          if (above.length > 0 && !(above.length === 1 && above[0]!.kind === "case")) {
            this.unclosed(this.stack[this.stack.length - 1]!);
          }
          this.stack = this.stack.slice(0, at + 1);
          before = this.level();
          this.push("case", index);
        }
      } else if (OPENER_KIND[kind] !== undefined) {
        this.push(OPENER_KIND[kind]!, index);
      }
      if (first) {
        lineLevel = before;
      }
    }
    return lineLevel === null ? this.level() : lineLevel;
  }

  startProcedure(index: number): void {
    const floor = this.procFloor();
    if (floor >= 0) {
      const top = this.stack[this.stack.length - 1]!;
      this.unclosed(top.kind !== "proc" ? top : this.stack[floor]!);
      if (this.procStart !== null) {
        this.result.procedures.push([this.procStart, index - 1]);
      }
      this.stack = this.stack.slice(0, floor);
    } else if (
      this.stack.length > 0 &&
      (this.stack[this.stack.length - 1]!.kind === "type" ||
        this.stack[this.stack.length - 1]!.kind === "enum")
    ) {
      this.unclosed(this.stack[this.stack.length - 1]!);
      this.stack = this.stack.filter((b) => b.kind !== "type" && b.kind !== "enum");
    }
    this.closeRegion(index - 1);
    this.regionStart = index;
    this.procStart = index;
  }

  endProcedure(index: number): void {
    const at = this.find("proc");
    if (at < 0) {
      this.problem(index, "This End has no procedure to close.");
      this.closeRegion(index);
      this.regionStart = index + 1;
      return;
    }
    if (at !== this.stack.length - 1) {
      this.unclosed(this.stack[this.stack.length - 1]!);
    }
    this.stack = this.stack.slice(0, at);
    if (this.procStart !== null) {
      this.result.procedures.push([this.procStart, index]);
      this.procStart = null;
    }
    this.closeRegion(index);
    this.regionStart = index + 1;
  }

  close(kind: string, index: number): void {
    const at = this.find(kind);
    if (at < 0) {
      this.problem(index, `This ${CLOSER_TEXT[kind] ?? kind} has nothing to close.`);
      return;
    }
    const above = this.stack
      .slice(at + 1)
      .filter((b) => !(kind === "select" && b.kind === "case"));
    if (above.length > 0) {
      this.unclosed(above[above.length - 1]!);
    }
    this.stack = this.stack.slice(0, at);
  }
}

export interface StructureOptions {
  procedureBody?: boolean;
  caseArms?: boolean;
  typeMembers?: boolean;
  directiveArms?: boolean;
}

const structureCache = new WeakMap<Document, Map<string, Structure>>();

export function analyzeStructure(doc: Document, options: StructureOptions = {}): Structure {
  const procedureBody = options.procedureBody ?? true;
  const caseArms = options.caseArms ?? true;
  const typeMembers = options.typeMembers ?? true;
  const directiveArms = options.directiveArms ?? true;

  const cacheKey = `${procedureBody ? 1 : 0}${caseArms ? 1 : 0}${typeMembers ? 1 : 0}${directiveArms ? 1 : 0}`;
  let byOpts = structureCache.get(doc);
  if (byOpts) {
    const hit = byOpts.get(cacheKey);
    if (hit) return hit;
  } else {
    byOpts = new Map();
    structureCache.set(doc, byOpts);
  }

  const weights: Record<string, number> = {
    proc: procedureBody ? 1 : 0,
    select: caseArms ? 1 : 0,
    type: typeMembers ? 1 : 0,
    enum: typeMembers ? 1 : 0,
  };
  let result: Structure;
  if (!directiveArms) {
    result = new Walker(doc, weights, new Set()).walk();
  } else {
    const first = new Walker(doc, weights, new Set());
    const firstResult = first.walk();
    result =
      first.balancedCc.size === 0
        ? firstResult
        : new Walker(doc, weights, first.balancedCc).walk();
  }
  byOpts.set(cacheKey, result);
  return result;
}
