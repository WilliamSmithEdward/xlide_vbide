/*
 * Code Style presets, custom preset persistence, configuration model, normalization,
 * resolution, and TOML export.
 * Ported from pyPrettyVBA (src/pyprettyvba/config.py) with XLIDE selective auto-styling controls.
 */

import { HOSTS, type HostLibrary } from "./names.js";
import {
  RULES,
  RULES_BY_CODE,
  validateOptionValue,
  type FormatContext,
  type OptionValue,
  type Rule,
} from "./rules/index.js";

/** Built-in Code Style presets: Default (XLIDE's native formatting), Author (pyPrettyVBA), Minimal. */
export const CODE_STYLE_PRESETS = ["default", "author", "minimal"] as const;

export type CodeStylePreset = (typeof CODE_STYLE_PRESETS)[number];
export type IndentStyle = "space" | "tab";
export type LineEndingStyle = "auto" | "crlf" | "lf";

/** Prefix for user-saved custom Code Style preset IDs (`custom:<slug>`). */
export const CUSTOM_PRESET_PREFIX = "custom:";

const MAX_CUSTOM_PRESETS = 32;
const MAX_CUSTOM_PRESET_NAME_LENGTH = 60;

export interface CodeStyleRuleOverride {
  enabled: boolean;
  options?: Record<string, OptionValue>;
}

export interface CodeStyleAutoStyleConfig {
  /** Format the active VBA module automatically before saving the workbook. */
  formatOnSave: boolean;
  /** Run selectively chosen line-safe rules when committing a line with Enter. */
  onLineCommit: boolean;
  /** Auto-align declaration blocks when applying Quick Fix edits (e.g. Declare Variable). */
  onQuickFix: boolean;
  /** Rule codes selectively opted into live Enter / line-commit auto-styling. */
  lineCommitRules: string[];
}

export interface CodeStyleCustomPreset {
  /** User-chosen display name for the custom preset. */
  name: string;
  /** Underlying built-in preset used as baseline for rule overrides and TOML export. */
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
  /** Master on/off switch for all automatic code-style and formatting rules (replaces the old `none` preset). */
  enabled: boolean;
  /** Active preset ID: built-in (`"default" | "author" | "minimal"`) or custom (`"custom:<slug>"`). */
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
  return typeof value === "string" && value.startsWith(CUSTOM_PRESET_PREFIX) && value.length > CUSTOM_PRESET_PREFIX.length;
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
 * - `default`: closely matches XLIDE VBIDE's native Format Document (pyPrettyVBA's `xlide` preset).
 * - `author`: true 1:1 port of pyPrettyVBA's `author` preset.
 * - `minimal`: true 1:1 port of pyPrettyVBA's `minimal` preset.
 */
export function presetRulesFor(
  name: CodeStylePreset,
): Record<string, Record<string, OptionValue> | null> {
  if (name === "default") {
    const enabled: Record<string, Record<string, OptionValue>> = {
      indent: { case: false, directives: "column-zero" },
      "continuation-indent": { style: "relative", "closing-paren": "indent" },
      "keyword-case": { "expand-endif": false },
      "identifier-case": { library: "globals", members: "keep" },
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

  // author (exact 1:1 port of pyPrettyVBA `_preset_rules("author")`)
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
  if (name === "author") {
    return { lineEnding: "crlf", hosts: ["excel", "word", "powerpoint", "access"] };
  }
  return { lineEnding: "auto", hosts: ["excel"] };
}

export const DEFAULT_CODE_STYLE_CONFIG: CodeStyleConfig = {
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
    lineCommitRules: [],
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
      Object.keys(opts).length > 0 ? { enabled: ov.enabled, options: opts } : { enabled: ov.enabled };
  }
  return rules;
}

function cloneAutoStyle(auto: Readonly<CodeStyleAutoStyleConfig>): CodeStyleAutoStyleConfig {
  return {
    formatOnSave: auto.formatOnSave,
    onLineCommit: auto.onLineCommit,
    onQuickFix: auto.onQuickFix,
    lineCommitRules: [...auto.lineCommitRules],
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
    rules[code] =
      Object.keys(cleanOpts).length > 0 ? { enabled, options: cleanOpts } : { enabled };
  }
  return rules;
}

function normalizeLineEnding(raw: unknown, fallback: LineEndingStyle): LineEndingStyle {
  if (raw === "crlf") return "crlf";
  if (raw === "lf") return "lf";
  if (raw === "auto") return "auto";
  return fallback;
}

function normalizeAutoStyle(
  raw: unknown,
  legacyAutoAlign?: boolean,
): CodeStyleAutoStyleConfig {
  const rawAuto =
    raw && typeof raw === "object" && !Array.isArray(raw)
      ? (raw as Record<string, unknown>)
      : null;
  return {
    formatOnSave: rawAuto?.formatOnSave === true,
    onLineCommit: rawAuto?.onLineCommit !== false,
    onQuickFix:
      rawAuto?.onQuickFix !== undefined
        ? rawAuto.onQuickFix === true
        : legacyAutoAlign === true,
    lineCommitRules:
      rawAuto?.lineCommitRules !== undefined
        ? normalizeLineCommitRules(rawAuto.lineCommitRules)
        : legacyAutoAlign === true
          ? ["align-declarations"]
          : [],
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
    const base: CodeStylePreset = isCodeStylePreset(def.base) ? def.base : "default";
    const baseGlobals = presetGlobalsFor(base);
    const rawIndent =
      typeof def.indentWidth === "number" && Number.isFinite(def.indentWidth)
        ? def.indentWidth
        : 4;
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
        def.hosts !== undefined ? normalizeHosts(def.hosts, baseGlobals.hosts) : [...baseGlobals.hosts],
      rules: normalizeRuleOverrides(def.rules),
      autoStyle: normalizeAutoStyle(def.autoStyle),
    };
    count++;
  }
  return out;
}

export function basePresetOf(config: Pick<CodeStyleConfig, "preset" | "customPresets">): CodeStylePreset {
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
  legacy?: { formatIndentSize?: number; autoAlignAsKeywords?: boolean },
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
    } else if (rawPreset === "author" || rawPreset === "minimal") {
      preset = rawPreset;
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
    typeof obj.tabWidth === "number" && Number.isFinite(obj.tabWidth)
      ? obj.tabWidth
      : indentWidth;
  const tabWidth = Math.min(16, Math.max(1, Math.round(rawTab) || 4));

  const lineEnding = normalizeLineEnding(obj.lineEnding, presetGlobals.lineEnding);
  const hosts =
    obj.hosts !== undefined
      ? normalizeHosts(obj.hosts, presetGlobals.hosts)
      : [...presetGlobals.hosts];

  const rules = normalizeRuleOverrides(obj.rules);
  const autoStyle = normalizeAutoStyle(obj.autoStyle, legacy?.autoAlignAsKeywords);

  // Legacy migration: if no explicit codeStyle was stored yet and autoAlignAsKeywords was enabled,
  // turn on align-declarations in XLIDE column-29 mode so existing users see zero regression.
  if (!hasRaw && legacy?.autoAlignAsKeywords === true) {
    rules["align-declarations"] = { enabled: true, options: { style: "column" } };
  }

  return {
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

/**
 * Resolves the configured rule set for `config` regardless of the master `enabled` toggle.
 * Used by the UI and TOML exporter so saved rule choices stay inspectable even while paused.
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
    resolvedRules[rule.code] = values;
  }
  return resolvedRules;
}

export function resolveCodeStyleSettings(config: CodeStyleConfig): ResolvedCodeStyleSettings {
  const enabled = config.enabled !== false;
  const basePreset = basePresetOf(config);
  const resolvedRules = enabled ? resolveConfiguredRules(config) : {};

  return {
    enabled,
    preset: config.preset,
    basePreset,
    indentWidth: config.indentWidth,
    indentStyle: config.indentStyle,
    tabWidth: config.tabWidth,
    lineEnding: config.lineEnding,
    hosts: [...config.hosts],
    rules: resolvedRules,
    autoStyle: cloneAutoStyle(config.autoStyle),
  };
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

export function applyPresetToConfig(
  current: CodeStyleConfig,
  presetId: string,
): CodeStyleConfig {
  const next = cloneCodeStyleConfig(current);
  const customSlug = customPresetSlug(presetId);
  if (customSlug && next.customPresets[customSlug]) {
    const saved = next.customPresets[customSlug]!;
    return {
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

function sameOptionVal(a: OptionValue | undefined, b: OptionValue | undefined): boolean {
  if (Array.isArray(a) && Array.isArray(b)) {
    return a.length === b.length && a.every((v, idx) => v === b[idx]);
  }
  return a === b;
}

function sameStringList(a: readonly string[], b: readonly string[]): boolean {
  return a.length === b.length && a.every((v, idx) => v === b[idx]);
}

/**
 * Resets rules, globals, and auto-style triggers back to the active preset's exact baseline
 * (for built-in presets, restores default indent/tab width and auto-style trigger defaults as well).
 */
export function resetConfigToPreset(current: CodeStyleConfig): CodeStyleConfig {
  const next = cloneCodeStyleConfig(current);
  const customSlug = customPresetSlug(next.preset);
  if (customSlug && next.customPresets[customSlug]) {
    return applyPresetToConfig(next, next.preset);
  }
  const preset = basePresetOf(next);
  const globals = presetGlobalsFor(preset);
  return {
    enabled: next.enabled,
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
    !sameStringList(baseline.hosts, config.hosts) ||
    baseline.autoStyle.formatOnSave !== config.autoStyle.formatOnSave ||
    baseline.autoStyle.onLineCommit !== config.autoStyle.onLineCommit ||
    baseline.autoStyle.onQuickFix !== config.autoStyle.onQuickFix ||
    !sameStringList(baseline.autoStyle.lineCommitRules, config.autoStyle.lineCommitRules)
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

function tomlValue(val: OptionValue): string {
  if (typeof val === "boolean") return val ? "true" : "false";
  if (typeof val === "number") return String(val);
  if (typeof val === "string") return JSON.stringify(val);
  return `[${val.map((item) => JSON.stringify(item)).join(", ")}]`;
}

/** Serializes the current Code Style settings as a valid upstream `pyprettyvba.toml` configuration. */
export function toPyPrettyVbaToml(config: CodeStyleConfig): string {
  const base = basePresetOf(config);
  // Upstream pyPrettyVBA names XLIDE's default preset `"xlide"`.
  const upstreamPreset = base === "default" ? "xlide" : base;
  const lines: string[] = [
    "# Generated by XLIDE Code Style (compatible with pyPrettyVBA)",
    `preset = ${JSON.stringify(upstreamPreset)}`,
    `indent-width = ${config.indentWidth}`,
    `indent-style = ${JSON.stringify(config.indentStyle)}`,
    `tab-width = ${config.tabWidth}`,
    `line-ending = ${JSON.stringify(config.lineEnding)}`,
    `hosts = [${config.hosts.map((h) => JSON.stringify(h)).join(", ")}]`,
  ];

  const baseResolved = resolveConfiguredRules(applyPresetToConfig(config, base));
  // Upstream pyPrettyVBA CLI's `xlide` preset uses `indent.case = true`, `indent.directives = "indent"`,
  // and `trailing-whitespace.blank-lines = "indent"`. Compare against upstream CLI's baseline so
  // exported TOML reproduces XLIDE's exact Default behavior in CLI/CI as well.
  if (base === "default") {
    if (baseResolved["indent"]) {
      baseResolved["indent"] = {
        ...baseResolved["indent"],
        case: true,
        directives: "indent",
      };
    }
    if (baseResolved["trailing-whitespace"]) {
      baseResolved["trailing-whitespace"] = {
        ...baseResolved["trailing-whitespace"],
        "blank-lines": "indent",
      };
    }
  }
  const curResolved = config.enabled !== false ? resolveConfiguredRules(config) : {};
  const ruleLines: string[] = [];

  for (const rule of RULES) {
    const baseRule = baseResolved[rule.code];
    const curRule = curResolved[rule.code];
    if (!curRule) {
      if (baseRule) {
        ruleLines.push(`${rule.code} = false`);
      }
      continue;
    }
    const changedOpts: [string, OptionValue][] = [];
    for (const opt of rule.options) {
      // Omit XLIDE-only align-declarations `style` option in portable pyprettyvba.toml.
      if (rule.code === "align-declarations" && opt.name === "style") continue;
      const baseVal = baseRule ? baseRule[opt.name] : opt.default;
      const curVal = curRule[opt.name];
      if (curVal !== undefined && !sameOptionVal(baseVal, curVal)) {
        changedOpts.push([opt.name, curVal]);
      }
    }
    if (changedOpts.length > 0) {
      const inner = changedOpts.map(([k, v]) => `${k} = ${tomlValue(v)}`).join(", ");
      ruleLines.push(`${rule.code} = { ${inner} }`);
    } else if (!baseRule) {
      ruleLines.push(`${rule.code} = true`);
    }
  }

  if (ruleLines.length > 0) {
    lines.push("", "[rules]", ...ruleLines);
  }
  lines.push("");
  return lines.join("\n");
}
