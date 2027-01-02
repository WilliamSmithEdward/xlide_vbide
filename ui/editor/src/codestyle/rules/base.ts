/*
 * Base types for Code Style rules, options, findings, and execution context.
 */

import { visualDisplayWidth } from "../../visualcolumn.js";
import type { Document } from "../document.js";

export type RuleCategory =
  "layout" | "casing" | "spacing" | "statements" | "comments" | "literals" | "meta";

export type OptionValue = boolean | number | string | readonly string[];

export interface OptionSpec {
  readonly name: string;
  readonly kind: "boolean" | "number" | "choice" | "string-list" | "enum-list";
  readonly default: OptionValue;
  readonly doc: string;
  readonly choices?: readonly string[];
  readonly minimum?: number;
  readonly maximum?: number;
}

export interface Finding {
  readonly start: number;
  readonly end: number;
  readonly replacement: string | null;
  readonly message: string;
  readonly group?: string;
}

export class Origin {
  constructor(
    readonly text: string,
    private readonly backFn: ((pos: number) => number) | null = null,
  ) {}

  offset(current: number): number {
    return this.backFn === null ? current : this.backFn(current);
  }

  column(current: number, tabWidth: number): number {
    const original = this.offset(current);
    const lastN = this.text.lastIndexOf("\n", original - 1);
    const lastR = this.text.lastIndexOf("\r", original - 1);
    const start = Math.max(lastN, lastR) + 1;
    return visualDisplayWidth(this.text.slice(start, original), 0, tabWidth);
  }
}

export interface FormatContextInit {
  indentWidth?: number;
  indentStyle?: "space" | "tab";
  tabWidth?: number;
  lineEnding?: "auto" | "crlf" | "lf";
  filename?: string | null;
  moduleKind?: string | null;
  hosts?: readonly string[];
  projectNames?: ReadonlyMap<string, string>;
  projectDeclared?: ReadonlyMap<string, string>;
  projectMembers?: ReadonlyMap<string, string>;
  knownCodes?: ReadonlySet<string>;
  ruleSettings?: Readonly<Record<string, Readonly<Record<string, OptionValue>>>>;
  newline?: string;
}

export class FormatContext {
  readonly indentWidth: number;
  readonly indentStyle: "space" | "tab";
  readonly tabWidth: number;
  readonly lineEnding: "auto" | "crlf" | "lf";
  readonly filename: string | null;
  readonly moduleKind: string | null;
  readonly hosts: readonly string[];
  readonly projectNames: ReadonlyMap<string, string>;
  readonly projectDeclared: ReadonlyMap<string, string>;
  readonly projectMembers: ReadonlyMap<string, string>;
  readonly knownCodes: ReadonlySet<string>;
  readonly ruleSettings: Readonly<Record<string, Readonly<Record<string, OptionValue>>>>;
  readonly newline: string;
  origin: Origin = new Origin("");

  constructor(init: FormatContextInit = {}) {
    this.indentWidth = init.indentWidth ?? 4;
    this.indentStyle = init.indentStyle ?? "space";
    this.tabWidth = init.tabWidth ?? 4;
    this.lineEnding = init.lineEnding ?? "auto";
    this.filename = init.filename ?? null;
    this.moduleKind = init.moduleKind ?? null;
    this.hosts = init.hosts ?? ["excel"];
    this.projectNames = init.projectNames ?? new Map();
    this.projectDeclared = init.projectDeclared ?? new Map();
    this.projectMembers = init.projectMembers ?? new Map();
    this.knownCodes = init.knownCodes ?? new Set();
    this.ruleSettings = init.ruleSettings ?? {};
    this.newline = init.newline ?? "\r\n";
  }

  indentText(columns: number): string {
    if (columns <= 0) return "";
    if (this.indentStyle === "tab") {
      return "\t".repeat(Math.floor(columns / this.tabWidth)) + " ".repeat(columns % this.tabWidth);
    }
    return " ".repeat(columns);
  }

  width(whitespace: string): number {
    return visualDisplayWidth(whitespace, 0, this.tabWidth);
  }
}

export function displayWidth(text: string, startColumn: number, tabWidth: number): number {
  return visualDisplayWidth(text, startColumn, tabWidth);
}

export interface RuleDescriptor {
  readonly code: string;
  readonly summary: string;
  readonly category: RuleCategory;
  readonly defaultEnabled: boolean;
  readonly fixable: boolean;
  readonly vbeCanonical: boolean;
  /** True when the rule is safe to run selectively on Enter / line commit. */
  readonly lineCommitSafe: boolean;
  /** False when the rule is already reported by the semantic linter and should not offer a duplicate Problems toggle. */
  readonly problemsEligible?: boolean;
  readonly options: readonly OptionSpec[];
  create(settings: Readonly<Record<string, OptionValue>>, context: FormatContext): Rule;
}

export abstract class Rule {
  readonly settings: Record<string, OptionValue>;

  constructor(
    readonly descriptor: RuleDescriptor,
    settings: Readonly<Record<string, OptionValue>>,
    readonly context: FormatContext,
  ) {
    const resolved: Record<string, OptionValue> = {};
    for (const opt of descriptor.options) {
      resolved[opt.name] = Array.isArray(opt.default) ? [...opt.default] : opt.default;
    }
    for (const [k, v] of Object.entries(settings)) {
      resolved[k] = Array.isArray(v) ? [...v] : v;
    }
    this.settings = resolved;
  }

  get code(): string {
    return this.descriptor.code;
  }

  abstract run(doc: Document): Iterable<Finding>;
}

export function validateOptionValue(spec: OptionSpec, value: unknown): OptionValue | null {
  if (spec.kind === "boolean") {
    return typeof value === "boolean" ? value : null;
  }
  if (spec.kind === "number") {
    if (typeof value !== "number" || !Number.isFinite(value)) return null;
    const rounded = Math.round(value);
    if (spec.minimum !== undefined && rounded < spec.minimum) return spec.minimum;
    if (spec.maximum !== undefined && rounded > spec.maximum) return spec.maximum;
    return rounded;
  }
  if (spec.kind === "choice") {
    if (typeof value !== "string" || !spec.choices) return null;
    return spec.choices.includes(value) ? value : null;
  }
  if (spec.kind === "enum-list") {
    if (!Array.isArray(value) || !spec.choices) return null;
    const allowed = new Set(spec.choices);
    const out: string[] = [];
    for (const item of value) {
      if (typeof item === "string" && allowed.has(item) && !out.includes(item)) {
        out.push(item);
      }
    }
    return out;
  }
  if (spec.kind === "string-list") {
    if (!Array.isArray(value)) return null;
    const out: string[] = [];
    for (const item of value) {
      if (typeof item === "string" && item.length > 0 && item.length <= 16 && !out.includes(item)) {
        out.push(item);
      }
    }
    return out;
  }
  return null;
}
