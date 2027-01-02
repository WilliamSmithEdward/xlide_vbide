/*
 * Code Style presets, custom preset persistence, configuration model, normalization,
 * resolution, and XLIDE JSON export/import.
 */

import { HOSTS, type HostLibrary } from "./names.js";
import {
  FIXABLE_RULE_CODES,
  PROBLEM_ELIGIBLE_RULE_SET,
  RULES,
  RULES_BY_CODE,
  validateOptionValue,
  type FormatContext,
  type OptionValue,
  type Rule,
} from "./rules/index.js";

/** Schema version for persisted Code Style config (v2 adds per-rule save/problem triggers and v1 Default Enter migration, #673). */
export const CURRENT_CODE_STYLE_SCHEMA_VERSION = 2;

/** Built-in Code Style presets: Default (XLIDE's native baseline), Full (all rules), Minimal. */
export const CODE_STYLE_PRESETS = ["default", "full", "minimal"] as const;

export type CodeStylePreset = (typeof CODE_STYLE_PRESETS)[number];
export type IndentStyle = "space" | "tab";
export type LineEndingStyle = "auto" | "crlf" | "lf";

/** Prefix for user-saved custom Code Style preset IDs (`custom:<slug>`). */
export const CUSTOM_PRESET_PREFIX = "custom:";

export const MAX_CUSTOM_PRESETS = 32;
const MAX_CUSTOM_PRESET_NAME_LENGTH = 60;

export interface CodeStyleRuleOverride {
  enabled: boolean;
  options?: Record<string, OptionValue>;
}

export interface CodeStyleAutoStyleConfig {
  /** Format the active VBA module automatically before saving the file. */
  formatOnSave: boolean;
  /** Run selectively chosen line-safe rules when committing a line with Enter. */
  onLineCommit: boolean;
  /** Auto-align declaration blocks when applying Quick Fix edits (e.g. Declare Variable). */
  onQuickFix: boolean;
  /** Rule codes selectively opted into live Enter / line-commit auto-styling. */
  lineCommitRules: string[];
  /** Fixable rule codes selectively opted into Format on Save (#673). */
  saveRules: string[];
  /** Rule codes surfaced as info diagnostics in the Problems pane and editor (#673). */
  problemRules: string[];
}

export interface CodeStyleCustomPreset {
  /** User-chosen display name for the custom preset. */
  name: string;
  /** Underlying built-in preset used as baseline for rule overrides and JSON export. */
  base: CodeStylePreset;
  indentWidth: number;
  indentStyle: IndentStyle;
  tabWidth: number;
  lineEnding: LineEndingStyle;
  hosts: HostLibrary[];
  rules: Record<string, CodeStyleRuleOverride>;
  autoStyle: CodeStyleAutoStyleConfig;
}

export interface CodeStyleConfig {
  /** Persisted schema version (`2` = current with per-rule Save/Problems triggers & v1 Default Enter migration). */
  schemaVersion: number;
  /** Master on/off switch for all automatic code-style and formatting rules. */
  enabled: boolean;
  /** Active preset ID: built-in (`"default" | "full" | "minimal"`) or custom (`"custom:<slug>"`). */
  preset: string;
  indentWidth: number;
  indentStyle: IndentStyle;
  tabWidth: number;
  lineEnding: LineEndingStyle;
  hosts: HostLibrary[];
  rules: Record<string, CodeStyleRuleOverride>;
  autoStyle: CodeStyleAutoStyleConfig;
  /** User-saved custom presets keyed by sanitized slug. */
  customPresets: Record<string, CodeStyleCustomPreset>;
}

export interface ResolvedCodeStyleSettings {
  readonly enabled: boolean;
  readonly preset: string;
  readonly basePreset: CodeStylePreset;
  readonly indentWidth: number;
  readonly indentStyle: IndentStyle;
  readonly tabWidth: number;
  readonly lineEnding: LineEndingStyle;
  readonly hosts: readonly HostLibrary[];
  readonly rules: Readonly<Record<string, Readonly<Record<string, OptionValue>>>>;
  readonly autoStyle: Readonly<CodeStyleAutoStyleConfig>;
}

export function isCodeStylePreset(value: unknown): value is CodeStylePreset {
  return typeof value === "string" && (CODE_STYLE_PRESETS as readonly string[]).includes(value);
}

export function isCustomPresetId(value: unknown): value is string {
  return (
    typeof value === "string" &&
    value.startsWith(CUSTOM_PRESET_PREFIX) &&
    value.length > CUSTOM_PRESET_PREFIX.length
  );
}

export function customPresetSlug(presetId: string): string | null {
  if (!isCustomPresetId(presetId)) return null;
  const slug = normalizeSlug(presetId.slice(CUSTOM_PRESET_PREFIX.length));
  return slug;
}

function normalizeSlug(raw: unknown): string | null {
  if (typeof raw !== "string") return null;
  const trimmed = raw.trim().toLowerCase();
  if (trimmed.length === 0 || trimmed.length > 48 || !/^[a-z0-9-]+$/.test(trimmed)) {
    return null;
  }
  return trimmed;
}

export function sanitizeCustomPresetName(raw: unknown): string {
  if (typeof raw !== "string") return "";
  let out = "";
  for (const ch of raw) {
    const code = ch.charCodeAt(0);
    if (code < 0x20 || code === 0x7f) continue;
    out += ch;
    if (out.length >= MAX_CUSTOM_PRESET_NAME_LENGTH) break;
  }
  return out.trim();
}

export function slugifyPresetName(name: string): string {
  const cleaned = name
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 36);
  return cleaned.length > 0 ? cleaned : "custom-preset";
}

export function uniqueCustomPresetSlug(
  name: string,
  existing: Readonly<Record<string, CodeStyleCustomPreset>>,
): string {
  const base = slugifyPresetName(name);
  if (!(base in existing)) return base;
  for (let i = 2; i < 1000; i++) {
    const candidate = `${base.slice(0, 42)}-${i}`;
    if (!(candidate in existing)) return candidate;
  }
  return `${base.slice(0, 36)}-${Date.now().toString(36).slice(-6)}`;
}

/**
 * Preset rule options (null means disabled):
 * - `default`: matches XLIDE's built-in formatting baseline without unexpected rewrites.
 * - `full`: enables all 27 Code Style rules with full formatting and hygiene conventions.
 * - `minimal`: whitespace, end-of-file, line endings, and suppression checks only.
 */
export function presetRulesFor(
  name: CodeStylePreset,
): Record<string, Record<string, OptionValue> | null> {
  if (name === "default") {
    const enabled: Record<string, Record<string, OptionValue>> = {
      "option-explicit": { apply: "new-modules" },
      indent: { case: false, directives: "column-zero" },
      "continuation-indent": { style: "relative", "closing-paren": "indent" },
      "keyword-case": { "expand-endif": false },
      "identifier-case": { library: "globals", members: "keep" },
      "declaration-placement": { position: "top", hoist: false },
      spacing: { collapse: false },
      "trailing-whitespace": { "blank-lines": "remove" },
      "suppression-directive": {},
    };
    const out: Record<string, Record<string, OptionValue> | null> = {};
    for (const rule of RULES) {
      out[rule.code] = enabled[rule.code] ?? null;
    }
    return out;
  }

  if (name === "minimal") {
    const keep = new Set([
      "trailing-whitespace",
      "end-of-file",
      "line-endings",
      "suppression-directive",
    ]);
    const out: Record<string, Record<string, OptionValue> | null> = {};
    for (const rule of RULES) {
      out[rule.code] = keep.has(rule.code) ? {} : null;
    }
    return out;
  }

  // full (all 27 rules enabled)
  const rules: Record<string, Record<string, OptionValue> | null> = {};
  for (const rule of RULES) {
    rules[rule.code] = rule.defaultEnabled ? {} : null;
  }
  for (const code of [
    "comment-space",
    "rem-comments",
    "let-keyword",
    "call-keyword",
    "split-statements",
    "one-declaration-per-line",
    "collapse-if",
    "align-declarations",
  ]) {
    rules[code] = {};
  }
  rules["line-endings"] = { style: "crlf" };
  rules["option-explicit"] = { apply: "all-modules" };
  rules["declaration-placement"] = { position: "top", hoist: true };
  rules["next-variable"] = { style: "omit" };
  rules["wrap-lines"] = { max: 120 };
  rules["max-line-length"] = { max: 120 };
  rules["trailing-comments"] = { position: "align" };
  rules["blank-lines"] = { "pad-blocks": true, "max-consecutive": 1 };
  rules["indent"] = { "column-zero": ["on-error-goto", "application-assignments"] };
  return rules;
}

export function presetGlobalsFor(name: CodeStylePreset): {
  lineEnding: LineEndingStyle;
  hosts: HostLibrary[];
} {
  if (name === "full") {
    return { lineEnding: "crlf", hosts: ["excel", "word", "powerpoint", "access"] };
  }
  return { lineEnding: "auto", hosts: ["excel"] };
}

export const DEFAULT_LINE_COMMIT_RULES: readonly string[] = [
  "identifier-case",
  "keyword-case",
  "spacing",
  "trailing-whitespace",
];

export const DEFAULT_CODE_STYLE_CONFIG: CodeStyleConfig = {
  schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
  enabled: true,
  preset: "default",
  indentWidth: 4,
  indentStyle: "space",
  tabWidth: 4,
  lineEnding: "auto",
  hosts: ["excel"],
  rules: {},
  autoStyle: {
    formatOnSave: false,
    onLineCommit: true,
    onQuickFix: false,
    lineCommitRules: [...DEFAULT_LINE_COMMIT_RULES],
    saveRules: [],
    problemRules: [],
  },
  customPresets: {},
};

function cloneRuleOverrides(
  source: Readonly<Record<string, CodeStyleRuleOverride>>,
): Record<string, CodeStyleRuleOverride> {
  const rules: Record<string, CodeStyleRuleOverride> = {};
  for (const [code, ov] of Object.entries(source)) {
    const opts: Record<string, OptionValue> = {};
    if (ov.options) {
      for (const [k, v] of Object.entries(ov.options)) {
        opts[k] = Array.isArray(v) ? [...v] : v;
      }
    }
    rules[code] =
      Object.keys(opts).length > 0
        ? { enabled: ov.enabled, options: opts }
        : { enabled: ov.enabled };
  }
  return rules;
}

function cloneAutoStyle(auto: Readonly<CodeStyleAutoStyleConfig>): CodeStyleAutoStyleConfig {
  return {
    formatOnSave: auto.formatOnSave,
    onLineCommit: auto.onLineCommit,
    onQuickFix: auto.onQuickFix,
    lineCommitRules: [...auto.lineCommitRules].sort(),
    saveRules: [...(auto.saveRules ?? [])].sort(),
    problemRules: [...(auto.problemRules ?? [])].sort(),
  };
}

function cloneCustomPreset(preset: Readonly<CodeStyleCustomPreset>): CodeStyleCustomPreset {
  return {
    name: preset.name,
    base: preset.base,
    indentWidth: preset.indentWidth,
    indentStyle: preset.indentStyle,
    tabWidth: preset.tabWidth,
    lineEnding: preset.lineEnding,
    hosts: [...preset.hosts],
    rules: cloneRuleOverrides(preset.rules),
    autoStyle: cloneAutoStyle(preset.autoStyle),
  };
}

export function cloneCodeStyleConfig(config: CodeStyleConfig): CodeStyleConfig {
  const customPresets: Record<string, CodeStyleCustomPreset> = {};
  for (const [slug, preset] of Object.entries(config.customPresets ?? {})) {
    customPresets[slug] = cloneCustomPreset(preset);
  }
  return {
    schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
    enabled: config.enabled !== false,
    preset: config.preset,
    indentWidth: config.indentWidth,
    indentStyle: config.indentStyle,
    tabWidth: config.tabWidth,
    lineEnding: config.lineEnding,
    hosts: [...config.hosts],
    rules: cloneRuleOverrides(config.rules),
    autoStyle: cloneAutoStyle(config.autoStyle),
    customPresets,
  };
}

function normalizeHosts(raw: unknown, fallback: readonly HostLibrary[]): HostLibrary[] {
  if (!Array.isArray(raw)) return [...fallback];
  const out: HostLibrary[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const lower = item.trim().toLowerCase() as HostLibrary;
    if ((HOSTS as readonly string[]).includes(lower) && !out.includes(lower)) {
      out.push(lower);
    }
  }
  return out;
}

function normalizeLineCommitRules(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const out: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const code = item.trim().toLowerCase();
    const rule = RULES_BY_CODE.get(code);
    if (rule && rule.lineCommitSafe && !out.includes(code)) {
      out.push(code);
    }
  }
  out.sort();
  return out;
}

function normalizeSaveRules(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const out: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const code = item.trim().toLowerCase();
    const rule = RULES_BY_CODE.get(code);
    if (rule && rule.fixable && !out.includes(code)) {
      out.push(code);
    }
  }
  out.sort();
  return out;
}

function normalizeProblemRules(raw: unknown): string[] {
  if (!Array.isArray(raw)) return [];
  const out: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const code = item.trim().toLowerCase();
    if (PROBLEM_ELIGIBLE_RULE_SET.has(code) && !out.includes(code)) {
      out.push(code);
    }
  }
  out.sort();
  return out;
}

function normalizeRuleOverrides(raw: unknown): Record<string, CodeStyleRuleOverride> {
  const rules: Record<string, CodeStyleRuleOverride> = {};
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
    return rules;
  }
  for (const [rawCode, rawOverride] of Object.entries(raw as Record<string, unknown>)) {
    const code = rawCode.trim().toLowerCase();
    const descriptor = RULES_BY_CODE.get(code);
    if (!descriptor) continue;
    if (typeof rawOverride === "boolean") {
      rules[code] = { enabled: rawOverride };
      continue;
    }
    if (!rawOverride || typeof rawOverride !== "object" || Array.isArray(rawOverride)) continue;
    const ovObj = rawOverride as Record<string, unknown>;
    const enabled = ovObj.enabled !== false;
    const cleanOpts: Record<string, OptionValue> = {};
    const optBag =
      ovObj.options && typeof ovObj.options === "object" && !Array.isArray(ovObj.options)
        ? (ovObj.options as Record<string, unknown>)
        : ovObj;
    for (const spec of descriptor.options) {
      if (!(spec.name in optBag)) continue;
      const validated = validateOptionValue(spec, optBag[spec.name]);
      if (validated !== null) {
        cleanOpts[spec.name] = validated;
      }
    }
    rules[code] = Object.keys(cleanOpts).length > 0 ? { enabled, options: cleanOpts } : { enabled };
  }
  return rules;
}

function normalizeLineEnding(raw: unknown, fallback: LineEndingStyle): LineEndingStyle {
  if (raw === "crlf") return "crlf";
  if (raw === "lf") return "lf";
  if (raw === "auto") return "auto";
  return fallback;
}

function normalizeAutoStyle(raw: unknown, legacyAutoAlign?: boolean): CodeStyleAutoStyleConfig {
  const rawAuto =
    raw && typeof raw === "object" && !Array.isArray(raw) ? (raw as Record<string, unknown>) : null;
  let lineCommitRules: string[];
  if (rawAuto?.lineCommitRules !== undefined) {
    lineCommitRules = normalizeLineCommitRules(rawAuto.lineCommitRules);
  } else {
    const defaults = new Set<string>(DEFAULT_LINE_COMMIT_RULES);
    if (legacyAutoAlign === true) {
      defaults.add("align-declarations");
    }
    lineCommitRules = [...defaults].sort();
  }

  let saveRules: string[];
  let formatOnSave: boolean;
  if (rawAuto?.saveRules !== undefined) {
    saveRules = normalizeSaveRules(rawAuto.saveRules);
    formatOnSave =
      rawAuto.formatOnSave !== undefined
        ? rawAuto.formatOnSave === true && saveRules.length > 0
        : saveRules.length > 0;
  } else if (rawAuto?.formatOnSave === true) {
    saveRules = [...FIXABLE_RULE_CODES];
    formatOnSave = true;
  } else {
    saveRules = [];
    formatOnSave = false;
  }

  const problemRules =
    rawAuto?.problemRules !== undefined ? normalizeProblemRules(rawAuto.problemRules) : [];

  return {
    formatOnSave,
    onLineCommit: rawAuto?.onLineCommit !== false,
    onQuickFix:
      rawAuto?.onQuickFix !== undefined ? rawAuto.onQuickFix === true : legacyAutoAlign === true,
    lineCommitRules,
    saveRules,
    problemRules,
  };
}

function normalizeCustomPresets(raw: unknown): Record<string, CodeStyleCustomPreset> {
  const out: Record<string, CodeStyleCustomPreset> = {};
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
    return out;
  }
  let count = 0;
  for (const [rawSlug, rawDef] of Object.entries(raw as Record<string, unknown>)) {
    if (count >= MAX_CUSTOM_PRESETS) break;
    const slug = normalizeSlug(rawSlug);
    if (!slug || !rawDef || typeof rawDef !== "object" || Array.isArray(rawDef)) continue;
    const def = rawDef as Record<string, unknown>;
    const name = sanitizeCustomPresetName(def.name);
    if (name.length === 0) continue;
    const rawBase = typeof def.base === "string" ? def.base.trim().toLowerCase() : "";
    const base: CodeStylePreset =
      rawBase === "full" || rawBase === "author"
        ? "full"
        : rawBase === "minimal"
          ? "minimal"
          : "default";
    const baseGlobals = presetGlobalsFor(base);
    const rawIndent =
      typeof def.indentWidth === "number" && Number.isFinite(def.indentWidth) ? def.indentWidth : 4;
    const indentWidth = Math.min(16, Math.max(1, Math.round(rawIndent) || 4));
    const indentStyle: IndentStyle = def.indentStyle === "tab" ? "tab" : "space";
    const rawTab =
      typeof def.tabWidth === "number" && Number.isFinite(def.tabWidth)
        ? def.tabWidth
        : indentWidth;
    const tabWidth = Math.min(16, Math.max(1, Math.round(rawTab) || 4));
    out[slug] = {
      name,
      base,
      indentWidth,
      indentStyle,
      tabWidth,
      lineEnding: normalizeLineEnding(def.lineEnding, baseGlobals.lineEnding),
      hosts:
        def.hosts !== undefined
          ? normalizeHosts(def.hosts, baseGlobals.hosts)
          : [...baseGlobals.hosts],
      rules: normalizeRuleOverrides(def.rules),
      autoStyle: normalizeAutoStyle(def.autoStyle),
    };
    count++;
  }
  return out;
}

export function basePresetOf(
  config: Pick<CodeStyleConfig, "preset" | "customPresets">,
): CodeStylePreset {
  if (isCodeStylePreset(config.preset)) {
    return config.preset;
  }
  const slug = customPresetSlug(config.preset);
  if (slug && config.customPresets && config.customPresets[slug]) {
    return config.customPresets[slug]!.base;
  }
  return "default";
}

export function activeCustomPresetOf(config: CodeStyleConfig): {
  slug: string;
  preset: CodeStyleCustomPreset;
} | null {
  const slug = customPresetSlug(config.preset);
  if (!slug) return null;
  const preset = config.customPresets[slug];
  return preset ? { slug, preset } : null;
}

export function normalizeCodeStyleConfig(
  raw: unknown,
  legacy?: {
    formatIndentSize?: number;
    autoAlignAsKeywords?: boolean;
    insertOptionExplicit?: boolean;
    declareVariablePosition?: "top" | "aboveUsage";
    smartEnterOmitNextVariable?: boolean;
  },
): CodeStyleConfig {
  const hasRaw =
    raw !== null && raw !== undefined && typeof raw === "object" && !Array.isArray(raw);
  const obj = hasRaw ? (raw as Record<string, unknown>) : {};

  const customPresets = normalizeCustomPresets(obj.customPresets);

  let enabled = obj.enabled !== false;
  let preset = "default";
  if (typeof obj.preset === "string") {
    const rawPreset = obj.preset.trim().toLowerCase();
    if (rawPreset === "default" || rawPreset === "xlide") {
      preset = "default";
    } else if (rawPreset === "full" || rawPreset === "author") {
      preset = "full";
    } else if (rawPreset === "minimal") {
      preset = "minimal";
    } else if (rawPreset === "none") {
      preset = "default";
      enabled = false;
    } else if (rawPreset.startsWith(CUSTOM_PRESET_PREFIX)) {
      const slug = normalizeSlug(rawPreset.slice(CUSTOM_PRESET_PREFIX.length));
      preset = slug && slug in customPresets ? `${CUSTOM_PRESET_PREFIX}${slug}` : "default";
    }
  }

  const basePreset = basePresetOf({ preset, customPresets });
  const presetGlobals = presetGlobalsFor(basePreset);

  const rawIndent =
    typeof obj.indentWidth === "number" && Number.isFinite(obj.indentWidth)
      ? obj.indentWidth
      : (legacy?.formatIndentSize ?? 4);
  const indentWidth = Math.min(16, Math.max(1, Math.round(rawIndent) || 4));

  const indentStyle: IndentStyle = obj.indentStyle === "tab" ? "tab" : "space";

  const rawTab =
    typeof obj.tabWidth === "number" && Number.isFinite(obj.tabWidth) ? obj.tabWidth : indentWidth;
  const tabWidth = Math.min(16, Math.max(1, Math.round(rawTab) || 4));

  const rules = normalizeRuleOverrides(obj.rules);
  const ruleLineEnding = rules["line-endings"]?.options?.["style"];
  const lineEnding =
    ruleLineEnding === "auto" || ruleLineEnding === "crlf" || ruleLineEnding === "lf"
      ? ruleLineEnding
      : normalizeLineEnding(obj.lineEnding, presetGlobals.lineEnding);
  const hosts =
    obj.hosts !== undefined
      ? normalizeHosts(obj.hosts, presetGlobals.hosts)
      : [...presetGlobals.hosts];

  const rawSchemaVersion =
    typeof obj.schemaVersion === "number" && Number.isFinite(obj.schemaVersion)
      ? Math.trunc(obj.schemaVersion)
      : 0;
  let autoStyle = normalizeAutoStyle(obj.autoStyle, legacy?.autoAlignAsKeywords);

  // One-time v1 -> v2 upgrade migration for existing Default-preset users (#673):
  // Prior versions persisted `onLineCommit: true, lineCommitRules: []` (or `onLineCommit: false`
  // / `["align-declarations"]`) while running live keyword/identifier recasing unconditionally.
  // Upgrade those v1 Default configs once by unioning their active v1 rules with the 4 defaults,
  // stamping `schemaVersion: 2` so any future explicit opt-out is always respected.
  if (
    hasRaw &&
    rawSchemaVersion < CURRENT_CODE_STYLE_SCHEMA_VERSION &&
    enabled &&
    preset === "default"
  ) {
    const merged = new Set<string>(autoStyle.onLineCommit ? autoStyle.lineCommitRules : []);
    for (const code of DEFAULT_LINE_COMMIT_RULES) {
      merged.add(code);
    }
    autoStyle = {
      ...autoStyle,
      onLineCommit: true,
      lineCommitRules: [...merged].sort(),
    };
  }

  // Legacy migration when upgrading from settings stored before Code Style rules existed.
  if (!hasRaw) {
    if (legacy?.autoAlignAsKeywords === true) {
      rules["align-declarations"] = { enabled: true, options: { style: "column" } };
    }
    if (legacy?.insertOptionExplicit === false) {
      rules["option-explicit"] = { enabled: false };
    }
    if (legacy?.declareVariablePosition === "aboveUsage") {
      rules["declaration-placement"] = {
        enabled: true,
        options: { position: "aboveUsage", hoist: false },
      };
    }
    if (legacy?.smartEnterOmitNextVariable === true) {
      rules["next-variable"] = { enabled: true, options: { style: "omit" } };
    }
  }

  return {
    schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
    enabled,
    preset,
    indentWidth,
    indentStyle,
    tabWidth,
    lineEnding,
    hosts,
    rules,
    autoStyle,
    customPresets,
  };
}

/** Returns the set of enabled fixable rules that should run automatically on Save (#673). */
export function activeSaveRulesOf(config: CodeStyleConfig): Set<string> {
  const out = new Set<string>();
  if (config.enabled === false || !config.autoStyle.formatOnSave) {
    return out;
  }
  const resolved = resolveCodeStyleSettings(config);
  for (const code of config.autoStyle.saveRules ?? []) {
    const desc = RULES_BY_CODE.get(code);
    if (desc && desc.fixable && resolved.rules[code] !== undefined) {
      out.add(code);
    }
  }
  return out;
}

/** Returns the set of enabled problem-eligible rules that should emit info findings in the Problems pane (#673). */
export function activeProblemRulesOf(config: CodeStyleConfig): Set<string> {
  const out = new Set<string>();
  if (config.enabled === false) {
    return out;
  }
  const resolved = resolveCodeStyleSettings(config);
  for (const code of config.autoStyle.problemRules ?? []) {
    if (PROBLEM_ELIGIBLE_RULE_SET.has(code) && resolved.rules[code] !== undefined) {
      out.add(code);
    }
  }
  return out;
}

/**
 * Resolves the configured rule set for `config` regardless of the master `enabled` toggle.
 * Used by the UI and JSON exporter so saved rule choices stay inspectable even while paused.
 */
export function resolveConfiguredRules(
  config: CodeStyleConfig,
): Record<string, Record<string, OptionValue>> {
  const base = basePresetOf(config);
  const baseRules = presetRulesFor(base);
  const merged: Record<string, Record<string, OptionValue> | null> = {};
  for (const rule of RULES) {
    const b = baseRules[rule.code];
    merged[rule.code] = b ? { ...b } : null;
  }

  for (const [code, override] of Object.entries(config.rules)) {
    if (!RULES_BY_CODE.has(code)) continue;
    if (!override.enabled) {
      merged[code] = null;
    } else {
      const next: Record<string, OptionValue> = { ...(merged[code] ?? {}) };
      if (override.options) {
        for (const [k, v] of Object.entries(override.options)) {
          next[k] = Array.isArray(v) ? [...v] : v;
        }
      }
      merged[code] = next;
    }
  }

  const resolvedRules: Record<string, Record<string, OptionValue>> = {};
  for (const rule of RULES) {
    const active = merged[rule.code];
    if (active === null || active === undefined) continue;
    const values: Record<string, OptionValue> = {};
    for (const opt of rule.options) {
      values[opt.name] = Array.isArray(opt.default) ? [...opt.default] : opt.default;
    }
    for (const [k, v] of Object.entries(active)) {
      values[k] = Array.isArray(v) ? [...v] : v;
    }
    if (
      rule.code === "line-endings" &&
      config.rules["line-endings"]?.options?.["style"] === undefined
    ) {
      values["style"] = config.lineEnding;
    }
    resolvedRules[rule.code] = values;
  }
  return resolvedRules;
}

export function resolveCodeStyleSettings(config: CodeStyleConfig): ResolvedCodeStyleSettings {
  const enabled = config.enabled !== false;
  const basePreset = basePresetOf(config);
  const resolvedRules = enabled ? resolveConfiguredRules(config) : {};
  const ruleLineEnding = resolvedRules["line-endings"]?.["style"];
  const effectiveLineEnding: LineEndingStyle =
    ruleLineEnding === "auto" || ruleLineEnding === "crlf" || ruleLineEnding === "lf"
      ? ruleLineEnding
      : config.lineEnding;

  return {
    enabled,
    preset: config.preset,
    basePreset,
    indentWidth: config.indentWidth,
    indentStyle: config.indentStyle,
    tabWidth: config.tabWidth,
    lineEnding: effectiveLineEnding,
    hosts: [...config.hosts],
    rules: resolvedRules,
    autoStyle: cloneAutoStyle(config.autoStyle),
  };
}

/**
 * Derives the editor settings that are owned by Code Style rules (`option-explicit`,
 * `declaration-placement`, `next-variable`) so New Module, Quick Fix, and Smart Enter stay in sync.
 * When Code Style is paused (`enabled === false`), rule-owned overrides stand down cleanly.
 */
export function deriveRuleSyncedSettings(config: CodeStyleConfig): {
  insertOptionExplicit: boolean;
  declareVariablePosition: "top" | "aboveUsage";
  smartEnterOmitNextVariable: boolean;
} {
  if (config.enabled === false) {
    return {
      insertOptionExplicit: false,
      declareVariablePosition: "top",
      smartEnterOmitNextVariable: false,
    };
  }
  const resolved = resolveConfiguredRules(config);
  const insertOptionExplicit = Boolean(resolved["option-explicit"]);
  const rawPos = resolved["declaration-placement"]?.["position"];
  const declareVariablePosition: "top" | "aboveUsage" =
    rawPos === "aboveUsage" ? "aboveUsage" : "top";
  const nextVar = resolved["next-variable"];
  const smartEnterOmitNextVariable = Boolean(nextVar && nextVar["style"] !== "explicit");
  return { insertOptionExplicit, declareVariablePosition, smartEnterOmitNextVariable };
}

/**
 * Returns true when `config` has declaration alignment active on Quick Fix or on Enter,
 * mirroring `ProductSettings.IsLegacyAutoAlignActive` in C# so TS and host stay in sync.
 */
export function isLegacyAutoAlignActive(config: CodeStyleConfig): boolean {
  if (config.enabled === false) {
    return false;
  }
  const resolved = resolveConfiguredRules(config);
  if (!resolved["align-declarations"]) {
    return false;
  }
  return (
    config.autoStyle.onQuickFix ||
    (config.autoStyle.onLineCommit &&
      config.autoStyle.lineCommitRules.includes("align-declarations"))
  );
}

export function instantiateRules(
  resolved: ResolvedCodeStyleSettings,
  context: FormatContext,
  onlyCodes?: ReadonlySet<string>,
): Rule[] {
  if (!resolved.enabled) return [];
  const out: Rule[] = [];
  for (const descriptor of RULES) {
    const opts = resolved.rules[descriptor.code];
    if (!opts) continue;
    if (onlyCodes && !onlyCodes.has(descriptor.code)) continue;
    out.push(descriptor.create(opts, context));
  }
  return out;
}

export function applyPresetToConfig(current: CodeStyleConfig, presetId: string): CodeStyleConfig {
  const next = cloneCodeStyleConfig(current);
  const customSlug = customPresetSlug(presetId);
  if (customSlug && next.customPresets[customSlug]) {
    const saved = next.customPresets[customSlug]!;
    return {
      schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
      enabled: next.enabled,
      preset: `${CUSTOM_PRESET_PREFIX}${customSlug}`,
      indentWidth: saved.indentWidth,
      indentStyle: saved.indentStyle,
      tabWidth: saved.tabWidth,
      lineEnding: saved.lineEnding,
      hosts: [...saved.hosts],
      rules: cloneRuleOverrides(saved.rules),
      autoStyle: cloneAutoStyle(saved.autoStyle),
      customPresets: next.customPresets,
    };
  }

  const builtIn: CodeStylePreset = isCodeStylePreset(presetId) ? presetId : "default";
  const presetGlobals = presetGlobalsFor(builtIn);
  return {
    schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
    enabled: next.enabled,
    preset: builtIn,
    indentWidth: next.indentWidth,
    indentStyle: next.indentStyle,
    tabWidth: next.tabWidth,
    lineEnding: presetGlobals.lineEnding,
    hosts: [...presetGlobals.hosts],
    rules: {},
    autoStyle: next.autoStyle,
    customPresets: next.customPresets,
  };
}

/** Disables every rule in `config` while preserving the master toggle so the user can cherry-pick rules. */
export function disableAllRulesInConfig(config: CodeStyleConfig): CodeStyleConfig {
  const next = cloneCodeStyleConfig(config);
  const baseRules = presetRulesFor(basePresetOf(next));
  next.rules = {};
  for (const rule of RULES) {
    if (baseRules[rule.code] !== null) {
      next.rules[rule.code] = { enabled: false };
    }
  }
  return next;
}

/**
 * Returns a copy of `config` scoped strictly to `focusRules`: rules outside `focusRules` are
 * explicitly disabled while rules inside `focusRules` keep their active state and options.
 * Used by dedicated per-setting preview slides so unrelated rules (such as pad-blocks or
 * end-of-file) never pollute another setting's diff highlight.
 */
export function scopeConfigToRules(
  config: CodeStyleConfig,
  focusRules: readonly string[],
): CodeStyleConfig {
  const next = cloneCodeStyleConfig(config);
  const configured = resolveConfiguredRules(next);
  const allowed = new Set(focusRules);
  const scopedRules: Record<string, CodeStyleRuleOverride> = {};
  for (const rule of RULES) {
    const opts = allowed.has(rule.code) ? configured[rule.code] : undefined;
    if (opts !== undefined) {
      scopedRules[rule.code] =
        Object.keys(opts).length > 0 ? { enabled: true, options: opts } : { enabled: true };
    } else {
      scopedRules[rule.code] = { enabled: false };
    }
  }
  next.rules = scopedRules;
  return next;
}

/** Saves the current Code Style configuration as a new named custom preset and activates it. */
export function saveAsCustomPreset(
  config: CodeStyleConfig,
  rawName: string,
): { config: CodeStyleConfig; slug: string } | null {
  const name = sanitizeCustomPresetName(rawName);
  if (name.length === 0) return null;
  const next = cloneCodeStyleConfig(config);
  if (Object.keys(next.customPresets).length >= MAX_CUSTOM_PRESETS) {
    return null;
  }
  const slug = uniqueCustomPresetSlug(name, next.customPresets);
  const base = basePresetOf(next);
  next.customPresets[slug] = {
    name,
    base,
    indentWidth: next.indentWidth,
    indentStyle: next.indentStyle,
    tabWidth: next.tabWidth,
    lineEnding: next.lineEnding,
    hosts: [...next.hosts],
    rules: cloneRuleOverrides(next.rules),
    autoStyle: cloneAutoStyle(next.autoStyle),
  };
  next.preset = `${CUSTOM_PRESET_PREFIX}${slug}`;
  return { config: next, slug };
}

/** Updates the currently active custom preset in place with the live configuration. */
export function updateActiveCustomPreset(config: CodeStyleConfig): CodeStyleConfig | null {
  const active = activeCustomPresetOf(config);
  if (!active) return null;
  const next = cloneCodeStyleConfig(config);
  next.customPresets[active.slug] = {
    name: active.preset.name,
    base: active.preset.base,
    indentWidth: next.indentWidth,
    indentStyle: next.indentStyle,
    tabWidth: next.tabWidth,
    lineEnding: next.lineEnding,
    hosts: [...next.hosts],
    rules: cloneRuleOverrides(next.rules),
    autoStyle: cloneAutoStyle(next.autoStyle),
  };
  return next;
}

/** Renames an existing custom preset while preserving its slug and active selection. */
export function renameCustomPreset(
  config: CodeStyleConfig,
  slug: string,
  rawName: string,
): CodeStyleConfig | null {
  const name = sanitizeCustomPresetName(rawName);
  if (name.length === 0 || !config.customPresets[slug]) return null;
  const next = cloneCodeStyleConfig(config);
  next.customPresets[slug] = {
    ...next.customPresets[slug]!,
    name,
  };
  return next;
}

/** Deletes a saved custom preset; if active, falls back cleanly to its underlying built-in preset. */
export function deleteCustomPreset(config: CodeStyleConfig, slug: string): CodeStyleConfig {
  const existing = config.customPresets[slug];
  if (!existing) return cloneCodeStyleConfig(config);
  const next = cloneCodeStyleConfig(config);
  delete next.customPresets[slug];
  if (next.preset === `${CUSTOM_PRESET_PREFIX}${slug}`) {
    return applyPresetToConfig(next, existing.base);
  }
  return next;
}

function sameStringList(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((v, idx) => v === b[idx]);
}

function sameStringSet(a: readonly string[], b: readonly string[]): boolean {
  if (a.length !== b.length) return false;
  return sameStringList([...a].sort(), [...b].sort());
}

function sameOptionVal(a: OptionValue | undefined, b: OptionValue | undefined): boolean {
  if (Array.isArray(a) && Array.isArray(b)) {
    return sameStringSet(a, b);
  }
  return a === b;
}

/**
 * Resets rules, globals, and auto-style triggers back to the active preset's exact baseline
 * (for built-in presets, restores default indent/tab width and auto-style trigger defaults as well).
 */
export function resetConfigToPreset(current: CodeStyleConfig): CodeStyleConfig {
  const next = cloneCodeStyleConfig(current);
  const customSlug = customPresetSlug(next.preset);
  if (customSlug && next.customPresets[customSlug]) {
    return {
      ...applyPresetToConfig(next, next.preset),
      enabled: true,
    };
  }
  const preset = basePresetOf(next);
  const globals = presetGlobalsFor(preset);
  return {
    schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
    enabled: true,
    preset,
    indentWidth: DEFAULT_CODE_STYLE_CONFIG.indentWidth,
    indentStyle: DEFAULT_CODE_STYLE_CONFIG.indentStyle,
    tabWidth: DEFAULT_CODE_STYLE_CONFIG.tabWidth,
    lineEnding: globals.lineEnding,
    hosts: [...globals.hosts],
    rules: {},
    autoStyle: cloneAutoStyle(DEFAULT_CODE_STYLE_CONFIG.autoStyle),
    customPresets: next.customPresets,
  };
}

/** True when any rule enablement, option value, global option, or auto-style trigger differs from the active preset. */
export function isCustomizedFromPreset(config: CodeStyleConfig): boolean {
  const baseline = resetConfigToPreset(config);
  if (
    baseline.indentWidth !== config.indentWidth ||
    baseline.indentStyle !== config.indentStyle ||
    baseline.tabWidth !== config.tabWidth ||
    baseline.lineEnding !== config.lineEnding ||
    !sameStringSet(baseline.hosts, config.hosts) ||
    baseline.autoStyle.formatOnSave !== config.autoStyle.formatOnSave ||
    baseline.autoStyle.onLineCommit !== config.autoStyle.onLineCommit ||
    baseline.autoStyle.onQuickFix !== config.autoStyle.onQuickFix ||
    !sameStringList(baseline.autoStyle.lineCommitRules, config.autoStyle.lineCommitRules) ||
    !sameStringList(baseline.autoStyle.saveRules ?? [], config.autoStyle.saveRules ?? []) ||
    !sameStringList(baseline.autoStyle.problemRules ?? [], config.autoStyle.problemRules ?? [])
  ) {
    return true;
  }
  const baseResolved = resolveConfiguredRules(baseline);
  const curResolved = resolveConfiguredRules(config);
  for (const rule of RULES) {
    const a = baseResolved[rule.code];
    const b = curResolved[rule.code];
    if (Boolean(a) !== Boolean(b)) return true;
    if (!a || !b) continue;
    for (const opt of rule.options) {
      if (!sameOptionVal(a[opt.name], b[opt.name])) return true;
    }
  }
  return false;
}

/** Serializes the current Code Style settings as portable `xlide-codestyle.json`. */
export function toXlideCodeStyleJson(config: CodeStyleConfig): string {
  const base = basePresetOf(config);
  const baseResolved = resolveConfiguredRules(applyPresetToConfig(config, base));
  const curResolved = resolveConfiguredRules(config);
  const ruleOverrides: Record<string, CodeStyleRuleOverride> = {};

  for (const rule of RULES) {
    const baseRule = baseResolved[rule.code];
    const curRule = curResolved[rule.code];
    if (!curRule) {
      if (baseRule) {
        ruleOverrides[rule.code] = { enabled: false };
      }
      continue;
    }
    const changedOpts: Record<string, OptionValue> = {};
    for (const opt of rule.options) {
      const baseVal = baseRule ? baseRule[opt.name] : opt.default;
      const curVal = curRule[opt.name];
      if (curVal !== undefined && !sameOptionVal(baseVal, curVal)) {
        changedOpts[opt.name] = Array.isArray(curVal) ? [...curVal] : curVal;
      }
    }
    if (Object.keys(changedOpts).length > 0) {
      ruleOverrides[rule.code] = { enabled: true, options: changedOpts };
    } else if (!baseRule) {
      ruleOverrides[rule.code] = { enabled: true };
    }
  }

  const payload = {
    format: "xlide-codestyle",
    version: 2,
    schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION,
    enabled: config.enabled !== false,
    preset: base,
    indentWidth: config.indentWidth,
    indentStyle: config.indentStyle,
    tabWidth: config.tabWidth,
    lineEnding: config.lineEnding,
    hosts: [...config.hosts],
    rules: ruleOverrides,
    autoStyle: cloneAutoStyle(config.autoStyle),
  };
  return `${JSON.stringify(payload, null, 2)}\n`;
}

/** Parses and validates an imported `xlide-codestyle.json` payload, preserving existing custom presets. */
export function parseXlideCodeStyleJson(
  raw: string,
  current: CodeStyleConfig,
): { config: CodeStyleConfig } | { error: string } {
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return { error: "empty" };
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(trimmed);
  } catch {
    return { error: "syntax" };
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    return { error: "shape" };
  }
  const obj = parsed as Record<string, unknown>;
  const hasKnownKey =
    obj.format === "xlide-codestyle" ||
    "preset" in obj ||
    "rules" in obj ||
    "indentWidth" in obj ||
    "autoStyle" in obj;
  if (!hasKnownKey) {
    return { error: "shape" };
  }
  const normalized = normalizeCodeStyleConfig({
    ...obj,
    ...(typeof obj.schemaVersion !== "number" && obj.version === 2
      ? { schemaVersion: CURRENT_CODE_STYLE_SCHEMA_VERSION }
      : {}),
    customPresets: current.customPresets,
  });
  return { config: normalized };
}
